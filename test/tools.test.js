// The tools as a host sees them: which get registered, what each declares, and
// what each hands the bridge. Runs without Outlook — the server is a recorder
// and the bridge a fake, or Gmail's with a stand-in for Google.
const test = require('node:test');
const assert = require('node:assert/strict');

const {registerOutlookTools, OUTLOOK_TOOL_NAMES} = require('../dist/index.js');
const {NotFoundError, AccountNotFoundError, createGmailBridge} = require('@dawnlit/outlook-bridge');
const {writeTemp} = require('./support');

/** Records registerTool calls the way McpServer receives them. */
function recordingServer() {
    const tools = new Map();
    return {
        tools,
        registerTool(name, config, handler) {
            assert.ok(!tools.has(name), `${name} registered twice`);
            tools.set(name, {config, handler});
            return {name};
        },
    };
}

/** A bridge whose every operation records its arguments and answers `answers[name]`. It has no settings to change. */
function fakeBridge(answers = {}) {
    const calls = [];
    return new Proxy({calls}, {
        get(target, name) {
            if (name === 'calls') return calls;
            if (name === 'withOptions') return undefined;
            return async (...args) => {
                calls.push({name, args});
                const answer = answers[name];
                return typeof answer === 'function' ? answer(...args) : answer;
            };
        },
    });
}

/** Parse arguments through a tool's own schema (applying its defaults) and run it, until `signal` cancels it. */
async function call(server, name, args = {}, signal = new AbortController().signal) {
    const tool = server.tools.get(name);
    assert.ok(tool, `${name} is registered`);
    return tool.handler(tool.config.inputSchema.parse(args), {mcpReq: {signal}});
}

const READ_ONLY_TOOLS = [
    'get_outlook_accounts', 'list_outlook_inbox', 'read_outlook_email_body', 'search_outlook_inbox',
    'read_selected_outlook_email', 'list_outlook_inbox_folders', 'list_outlook_signatures', 'outlook_templates',
    'save_outlook_attachment', 'read_outlook_attachment', 'outlook_drafts', 'outlook_bounces',
];

/** The tools with read AND write actions: read-only only when registered that way. */
const MIXED_TOOLS = ['outlook_templates', 'outlook_drafts', 'outlook_bounces'];

test('every tool registers by default, and the result names them', () => {
    const server = recordingServer();
    const registered = registerOutlookTools(server, {bridge: fakeBridge()});
    assert.deepEqual([...server.tools.keys()].sort(), [...OUTLOOK_TOOL_NAMES].sort());
    assert.deepEqual(Object.keys(registered).sort(), [...OUTLOOK_TOOL_NAMES].sort());
});

test('every tool declares a title, a description, an input schema and annotations', () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge()});
    for (const [name, {config}] of server.tools) {
        assert.ok(config.title, `${name} has a title`);
        assert.ok(config.description.length > 40, `${name} has a description`);
        assert.equal(typeof config.inputSchema.parse, 'function', `${name} has a schema`);
        assert.equal(typeof config.annotations.readOnlyHint, 'boolean', `${name} says whether it is read-only`);
        assert.doesNotMatch(config.description, /windows only/i, `${name} works on macOS too`);
    }
});

test('annotations mark exactly the tools that change nothing as read-only', () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge()});
    const readOnly = [...server.tools].filter(([, {config}]) => config.annotations.readOnlyHint).map(([name]) => name);
    assert.deepEqual(readOnly.sort(), READ_ONLY_TOOLS.filter(n => !MIXED_TOOLS.includes(n)).sort());
    for (const name of ['delete_outlook_emails', 'send_all_drafts', 'outlook_drafts', 'outlook_bounces']) {
        assert.equal(server.tools.get(name).config.annotations.destructiveHint, true, name);
    }
});

test('readOnly registers only tools that leave the mailbox unchanged, and only their read actions', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge(), readOnly: true});
    assert.deepEqual([...server.tools.keys()].sort(), [...READ_ONLY_TOOLS].sort());
    const writeAction = {outlook_templates: 'save', outlook_drafts: 'send', outlook_bounces: 'clean'};
    for (const name of MIXED_TOOLS) {
        const {config} = server.tools.get(name);
        assert.equal(config.annotations.readOnlyHint, true, name);
        assert.throws(() => config.inputSchema.parse({action: writeAction[name], email_account: 'a@b.com'}), name);
        assert.doesNotMatch(config.description, /'save' adds|'send' sends|'clean' deletes/);
    }
});

test('exclude leaves tools out, and an unknown name throws instead of registering everything', () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge(), exclude: ['send_all_drafts', 'delete_outlook_emails']});
    assert.ok(!server.tools.has('send_all_drafts'));
    assert.ok(!server.tools.has('delete_outlook_emails'));
    assert.ok(server.tools.has('send_outlook_email'));
    assert.throws(() => registerOutlookTools(recordingServer(), {exclude: ['send_all_draft']}), /Unknown Outlook tool/);
});

test('list_outlook_inbox maps its arguments onto the bridge, defaults included', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({readInboxEmails: []});
    registerOutlookTools(server, {bridge});
    await call(server, 'list_outlook_inbox', {email_account: 'a@b.com', folder: 'Sent Items'});
    assert.deepEqual(bridge.calls.at(-1), {
        name: 'readInboxEmails',
        args: ['a@b.com', {daysBack: 60, limit: 50, folder: 'Sent Items', previewChars: 600}],
    });
});

test('send_outlook_email merges both attachment parameters and passes bcc', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({sendOutlookEmail: {draftEntryId: ''}});
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'send_outlook_email', {
        email_account: 'a@b.com', to: 'x@y.com', bcc: 'z@y.com', subject: 's', html_body: 'b',
        attachment_path: '/tmp/one.pdf', attachment_paths: ['/tmp/two.pdf'], open_draft_window: false,
    });
    const [params] = bridge.calls.at(-1).args;
    assert.deepEqual(params.attachments, ['/tmp/one.pdf', '/tmp/two.pdf']);
    assert.equal(params.bcc, 'z@y.com');
    assert.equal(result.content[0].text, 'Draft saved to the Drafts folder.', 'no id, no id sentence');
});

test('send_outlook_email reports the id of a draft it saved silently', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge({sendOutlookEmail: {draftEntryId: 'D1'}})});
    const result = await call(server, 'send_outlook_email', {
        email_account: 'a@b.com', to: 'x@y.com', subject: 's', html_body: 'b', open_draft_window: false,
    });
    assert.equal(
        result.content[0].text,
        'Draft saved to the Drafts folder. Its entryId is D1 — pass it to outlook_drafts to send or delete exactly this draft.',
    );
});

test('send_outlook_email passes a signature name through for the bridge to resolve', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({sendOutlookEmail: {draftEntryId: ''}});
    registerOutlookTools(server, {bridge});
    await call(server, 'send_outlook_email', {
        email_account: 'a@b.com',
        to: 'x@y.com',
        subject: 's',
        html_body: 'b',
        signature: 'Work'
    });
    assert.equal(bridge.calls.at(-1).args[0].signatureName, 'Work');
});

function searchMatch(fields) {
    return {
        entryId: 'E', storeId: 'S', subject: 's', senderName: '', senderEmail: '', receivedTime: '',
        body: '', attachmentNames: [], folderPath: '\\\\a@b.com\\Inbox', ...fields,
    };
}

test('search_outlook_inbox maps its filter onto the bridge and returns the newest first, without bodies', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        searchInboxByFilter: [
            searchMatch({entryId: 'OLD', receivedTime: '2026-09-01 09:00', body: 'old body'}),
            searchMatch({entryId: 'NEW', receivedTime: '2026-09-03 09:00', body: 'new body'}),
            searchMatch({entryId: 'MID', receivedTime: '2026-09-02 09:00', body: 'mid body'}),
        ],
    });
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'search_outlook_inbox', {
        email_account: 'a@b.com', subject: '*offer*', subject_regex: 'offer|quote', folders: ['Clients'], limit: 2,
    });
    const [account, filter] = bridge.calls.at(-1).args;
    assert.equal(account, 'a@b.com');
    assert.equal(filter.daysBack, 60);
    assert.equal(filter.subjectLike, '*offer*');
    assert.ok(filter.subjectPattern.test('A QUOTE'), 'the regex is case-insensitive');
    assert.deepEqual(filter.includeFolders, ['Clients']);
    assert.equal(filter.includeBody, false);
    const payload = JSON.parse(result.content[0].text);
    assert.equal(payload.count, 3);
    assert.equal(payload.truncated, true);
    assert.deepEqual(payload.matches.map(m => m.entryId), ['NEW', 'MID']);
    assert.ok(!('body' in payload.matches[0]));
});

test('search_outlook_inbox caps bodies when asked for them, and refuses a regex that does not compile', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({searchInboxByFilter: [searchMatch({body: 'x'.repeat(150)})]});
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'search_outlook_inbox', {
        email_account: 'a@b.com',
        include_body: true,
        max_body_chars: 100
    });
    const [match] = JSON.parse(result.content[0].text).matches;
    assert.equal(match.body.length, 100);
    assert.equal(match.bodyTruncated, true);
    const bad = await call(server, 'search_outlook_inbox', {email_account: 'a@b.com', subject_regex: '(unclosed'});
    assert.equal(bad.isError, true);
    assert.match(bad.content[0].text, /^\[INVALID_REQUEST]/);
});

test('search_outlook_inbox reads subject_regex in Unicode mode, as .NET reads it on Windows', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({searchInboxByFilter: []});
    registerOutlookTools(server, {bridge});
    await call(server, 'search_outlook_inbox', {email_account: 'a@b.com', subject_regex: '^\\p{L}'});
    const [, filter] = bridge.calls.at(-1).args;
    assert.ok(filter.subjectPattern.unicode, 'the u flag reaches the bridge, which keeps it on macOS');
    assert.ok(filter.subjectPattern.test('Ärger mit der Lieferung'), '\\p{L} is a letter class, not the text "p{L}"');
    assert.ok(!filter.subjectPattern.test('2026 invoice'));
});

test('read_selected_outlook_email splits the new text from the quoted thread', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        readSelectedEmail: {
            entryId: 'E1', storeId: 'S1', subject: 'RE: Offer', senderName: 'Jo', senderEmail: 'jo@x.com',
            receivedTime: '2026-09-01 10:00', attachmentNames: ['a.pdf'],
            folderPath: '\\\\team@x.com\\[Gmail]\\Drafts',
            body: 'Yes, confirmed.\n\n-----Original Message-----\nFrom: us\nCan you confirm?',
        },
    });
    registerOutlookTools(server, {bridge});
    const payload = JSON.parse((await call(server, 'read_selected_outlook_email')).content[0].text);
    assert.equal(payload.entryId, 'E1');
    assert.equal(payload.storeId, 'S1');
    assert.equal(payload.folderPath, '\\\\team@x.com\\[Gmail]\\Drafts', 'the folder names the mailbox to act as');
    assert.equal(payload.body, 'Yes, confirmed.');
    assert.ok(payload.quotedLength > 0);
    assert.equal(payload.quotedOriginal, '');
});

test('outlook_bounces lists without changing anything, cleans only when asked, and reports sends', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({cleanUndeliverableEmails: {matched: []}, readBounceReport: {sends: []}});
    registerOutlookTools(server, {bridge});
    await call(server, 'outlook_bounces', {action: 'list', email_account: 'a@b.com'});
    assert.deepEqual(bridge.calls.at(-1), {
        name: 'cleanUndeliverableEmails',
        args: ['a@b.com', {daysBack: 30, dryRun: true}]
    });
    await call(server, 'outlook_bounces', {action: 'clean', email_account: 'a@b.com', days_back: 7});
    assert.deepEqual(bridge.calls.at(-1), {
        name: 'cleanUndeliverableEmails',
        args: ['a@b.com', {daysBack: 7, dryRun: false}]
    });
    await call(server, 'outlook_bounces', {action: 'report', email_account: 'a@b.com'});
    assert.deepEqual(bridge.calls.at(-1), {name: 'readBounceReport', args: ['a@b.com', {daysBack: 30}]});
});

test('a bridge failure comes back as an error result carrying its code', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: fakeBridge({
            readInboxEmails: () => {
                throw new AccountNotFoundError('nobody@x.com');
            }
        }),
    });
    const result = await call(server, 'list_outlook_inbox', {email_account: 'nobody@x.com'});
    assert.equal(result.isError, true);
    assert.match(result.content[0].text, /^\[ACCOUNT_NOT_FOUND\] /);
});

test('an action missing its ids fails as INVALID_REQUEST without reaching the bridge', async () => {
    const server = recordingServer();
    const bridge = fakeBridge();
    registerOutlookTools(server, {bridge});
    for (const [name, action] of [['outlook_drafts', 'delete'], ['outlook_drafts', 'send'], ['delete_outlook_emails', 'delete']]) {
        const result = await call(server, name, {action, email_account: 'a@b.com'});
        assert.equal(result.isError, true, `${name} ${action}`);
        assert.match(result.content[0].text, /^\[INVALID_REQUEST\] .*entry_ids/);
    }
    assert.equal(bridge.calls.length, 0);
});

test('reply_outlook_email reports the id of a reply it saved silently', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        replyOutlookEmail: {to: 'jo@x.com', subject: 'RE: Offer', repliedToSender: 'jo@x.com', draftEntryId: 'D1'},
    });
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'reply_outlook_email', {
        email_account: 'a@b.com', entry_id: 'E1', html_body: 'b', open_draft_window: false,
    });
    const [params] = bridge.calls.at(-1).args;
    assert.equal(params.sendImmediately, false);
    assert.equal(params.openDraftWindow, false);
    const payload = JSON.parse(result.content[0].text);
    assert.equal(payload.draftEntryId, 'D1', 'the id outlook_drafts takes');
    assert.equal(payload.status, 'draft saved silently to the Drafts folder');
    assert.match(server.tools.get('reply_outlook_email').config.description, /draftEntryId/);
});

test('reply_outlook_email needs a body or a template', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge()});
    const result = await call(server, 'reply_outlook_email', {email_account: 'a@b.com', entry_id: 'E1'});
    assert.equal(result.isError, true);
});

test('read_outlook_attachment returns an image as an image block beside its metadata', async () => {
    const file = writeTemp('scan.png', 'png bytes');
    const server = recordingServer();
    const bridge = fakeBridge({
        saveEmailAttachment: {
            path: file,
            fileName: 'scan.png',
            subject: 'Scan',
            senderName: '',
            senderEmail: 's@x.com',
            receivedTime: ''
        },
    });
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'read_outlook_attachment', {
        entry_id: 'E1',
        store_id: 'S1',
        file_name: 'scan.png'
    });
    assert.deepEqual(bridge.calls.at(-1).args, [{entryId: 'E1', storeId: 'S1'}, 'scan.png']);
    assert.equal(result.content.length, 2);
    assert.equal(JSON.parse(result.content[0].text).senderEmail, 's@x.com');
    assert.deepEqual(result.content[1], {
        type: 'image',
        data: Buffer.from('png bytes').toString('base64'),
        mimeType: 'image/png'
    });
});

test('read_outlook_attachment reports a missing attachment by code', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: fakeBridge({
            saveEmailAttachment: () => {
                throw new NotFoundError('attachment', "Attachment 'x.pdf' not found.");
            }
        }),
    });
    const result = await call(server, 'read_outlook_attachment', {entry_id: 'E1', file_name: 'x.pdf'});
    assert.equal(result.isError, true);
    assert.match(result.content[0].text, /^\[NOT_FOUND\] Attachment/);
});

test('a cancelled batch stops where it is: the drafts after it are not sent', async t => {
    const cancel = new AbortController();
    const sent = [];
    t.mock.method(globalThis, 'fetch', async (url, {body}) => {
        if (new URL(url).pathname.endsWith('/drafts/send')) {
            sent.push(JSON.parse(body).id);
            if (sent.length === 2) cancel.abort();
            return Response.json({id: 'M1'});
        }
        return Response.json({drafts: ['D1', 'D2', 'D3', 'D4'].map(id => ({id, message: {id: `M-${id}`}}))});
    });
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: createGmailBridge({
            accounts: () => ['a@b.com'],
            accessToken: () => 'token'
        })
    });
    const result = await call(server, 'outlook_drafts', {
        action: 'send', email_account: 'a@b.com', entry_ids: ['D1', 'D2', 'D3', 'D4'],
    }, cancel.signal);
    assert.deepEqual(sent, ['D1', 'D2']);
    assert.match(result.content[0].text, /^\[ABORTED\] /);
});

test('a call is stopped by its client or by the signal its host gave the bridge, whichever comes first', async () => {
    const host = new AbortController();
    const signals = [];
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: {
            options: {signal: host.signal},
            withOptions: ({signal}) => {
                signals.push(signal);
                return {getOutlookAccounts: async () => ['a@b.com']};
            },
        },
    });
    const client = new AbortController();
    await call(server, 'get_outlook_accounts', {}, client.signal);
    await call(server, 'get_outlook_accounts');
    client.abort();
    assert.deepEqual(signals.map(signal => signal.aborted), [true, false], 'one call\'s cancel leaves the others be');
    host.abort();
    assert.deepEqual(signals.map(signal => signal.aborted), [true, true]);
});

test('list_outlook_inbox_folders lists under the Inbox, or the whole mailbox when asked', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({listInboxFolders: []});
    registerOutlookTools(server, {bridge});
    await call(server, 'list_outlook_inbox_folders', {email_account: 'a@b.com'});
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', {from: 'inbox', maxDepth: 2}]);
    await call(server, 'list_outlook_inbox_folders', {email_account: 'a@b.com', from: 'mailbox', max_depth: 1});
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', {from: 'mailbox', maxDepth: 1}]);
});

test('list_outlook_signatures says which to use: the sending address\'s own where they are named by address', async () => {
    const noteFor = async names => {
        const server = recordingServer();
        registerOutlookTools(server, {bridge: fakeBridge({listOutlookSignatures: names})});
        return JSON.parse((await call(server, 'list_outlook_signatures')).content[0].text).note;
    };
    assert.match(await noteFor([]), /^No signatures found/);
    assert.match(await noteFor(['Work']), /use it without asking/);
    assert.match(await noteFor(['Work', 'a@b.com']), /ask the user which one/);
    for (const names of [['a@b.com', 'c@d.com'], ['c@d.com']]) {
        assert.match(await noteFor(names), /the one for the address you are sending from, and if there is none, ask/, 'even when there is only one');
    }
});

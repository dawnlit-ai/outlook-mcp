// The tools as a host sees them: which get registered, what each declares, and
// what each hands the bridge. Runs without Outlook — the server is a recorder
// and the bridge a fake, or Gmail's with a stand-in for Google.
const test = require('node:test');
const assert = require('node:assert/strict');

const {registerOutlookTools, OUTLOOK_TOOL_NAMES} = require('../dist/index.js');
const {OutlookError} = require('@dawnlit/outlook-bridge');
const {gmailBridge, writeTemp} = require('./support');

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
        get(target, name, bridge) {
            if (name === 'calls') return calls;
            if (name === 'withOptions') return () => bridge;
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

/** What a tool that answers in JSON answered. */
const answerOf = result => JSON.parse(result.content[0].text);

/** An email as the bridge returns it. */
function email(fields) {
    return {
        entryId: 'E', storeId: 'S', folderPath: '\\\\a@b.com\\Inbox', subject: 's', senderName: '', senderEmail: '',
        receivedTime: '', attachmentNames: [], body: '', quoted: '', ...fields,
    };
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
    const bridge = fakeBridge({listEmails: []});
    registerOutlookTools(server, {bridge});
    await call(server, 'list_outlook_inbox', {email_account: 'a@b.com', folder: 'Sent Items'});
    assert.deepEqual(bridge.calls.at(-1), {
        name: 'listEmails',
        args: ['a@b.com', {daysBack: 60, limit: 50, folder: 'Sent Items', includeBody: true}],
    });
    await call(server, 'list_outlook_inbox', {email_account: 'a@b.com', preview_chars: 0});
    assert.equal(bridge.calls.at(-1).args[1].includeBody, false, 'no preview, so no reading of bodies');
});

test('list_outlook_inbox previews an email with what it quotes, and says when there is more', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: fakeBridge({
            listEmails: [
                email({body: 'FYI', quoted: 'From: Jo\nSent: Monday\n\nThe rate is $900', attachmentNames: ['a.pdf']}),
                email({body: 'x'.repeat(601)}),
            ],
        }),
    });
    const list = async args => answerOf(await call(server, 'list_outlook_inbox', {email_account: 'a@b.com', ...args}));
    const [forward, long] = await list({});
    assert.equal(forward.bodyPreview, 'FYI\n\nFrom: Jo\nSent: Monday\n\nThe rate is $900', 'a forward says little without it');
    assert.deepEqual([forward.attachmentCount, forward.bodyTruncated], [1, false]);
    assert.deepEqual([long.bodyPreview, long.bodyTruncated], ['x'.repeat(600), true]);
    const [bare] = await list({preview_chars: 0});
    for (const name of ['body', 'quoted']) assert.ok(!(name in forward), name);
    for (const name of ['bodyPreview', 'bodyTruncated']) assert.ok(!(name in bare), `${name}, of a body never read`);
});

test('read_outlook_email_body holds the text to max_chars, and quotes the thread only when asked', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        readEmail: email({body: 'x'.repeat(600), quoted: 'y'.repeat(700), attachmentNames: ['a.pdf']}),
    });
    registerOutlookTools(server, {bridge});
    const read = async args => answerOf(await call(server, 'read_outlook_email_body', {
        entry_id: 'E', store_id: 'S', max_chars: 500, ...args,
    }));
    const own = await read({});
    assert.deepEqual(bridge.calls.at(-1), {name: 'readEmail', args: [{entryId: 'E', storeId: 'S'}]});
    assert.equal(own.body, 'x'.repeat(500));
    assert.deepEqual([own.truncated, own.bodyLength, own.attachmentCount], [true, 600, 1]);
    assert.deepEqual([own.quotedLength, own.quotedOriginal], [700, ''], 'its size is told, its text is not');
    assert.equal((await read({include_quoted: true})).quotedOriginal, 'y'.repeat(500));
});

test('send_outlook_email merges both attachment parameters and passes bcc', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({sendEmail: {draftEntryId: ''}});
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'send_outlook_email', {
        email_account: 'a@b.com', to: 'x@y.com', bcc: 'z@y.com', subject: 's', html_body: 'b',
        attachment_path: '/tmp/one.pdf', attachment_paths: ['/tmp/two.pdf'], open_draft_window: false,
    });
    const [account, params] = bridge.calls.at(-1).args;
    assert.equal(account, 'a@b.com');
    assert.deepEqual(params.attachments, ['/tmp/one.pdf', '/tmp/two.pdf']);
    assert.equal(params.bcc, 'z@y.com');
    assert.equal(result.content[0].text, 'Draft saved to the Drafts folder.', 'no id, no id sentence');
});

test('an email is sent only when send_immediately says so, and a draft opens unless told not to', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({sendEmail: {draftEntryId: ''}, replyToEmail: {draftEntryId: ''}});
    registerOutlookTools(server, {bridge});
    for (const [args, as, sent, replied] of [
        [{}, 'window', 'Draft opened for review.', 'draft opened for review'],
        [{open_draft_window: false}, 'draft', 'Draft saved to the Drafts folder.', 'draft saved silently to the Drafts folder'],
        [{send_immediately: true}, 'send', 'Email sent.', 'sent'],
        [{send_immediately: true, open_draft_window: false}, 'send', 'Email sent.', 'sent'],
    ]) {
        const email = await call(server, 'send_outlook_email', {
            email_account: 'a@b.com', to: 'x@y.com', subject: 's', html_body: 'b', ...args,
        });
        assert.equal(bridge.calls.at(-1).args[1].as, as, `a new email with ${JSON.stringify(args)}`);
        assert.equal(email.content[0].text, sent);
        const reply = await call(server, 'reply_outlook_email', {
            email_account: 'a@b.com', entry_id: 'E1', html_body: 'b', ...args,
        });
        assert.equal(bridge.calls.at(-1).args[2].as, as, `a reply with ${JSON.stringify(args)}`);
        assert.equal(answerOf(reply).status, replied);
    }
});

test('send_outlook_email reports the id of a draft it saved silently', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge({sendEmail: {draftEntryId: 'D1'}})});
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
    const bridge = fakeBridge({sendEmail: {draftEntryId: ''}});
    registerOutlookTools(server, {bridge});
    await call(server, 'send_outlook_email', {
        email_account: 'a@b.com',
        to: 'x@y.com',
        subject: 's',
        html_body: 'b',
        signature: 'Work'
    });
    assert.equal(bridge.calls.at(-1).args[1].signatureName, 'Work');
});

test('search_outlook_inbox maps its arguments onto the bridge and returns the first of its matches, without bodies', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        // Newest first, as the bridge answers.
        searchInbox: [
            email({entryId: 'NEW', receivedTime: '2026-09-03 09:00'}),
            email({entryId: 'MID', receivedTime: '2026-09-02 09:00', attachmentNames: ['a.pdf']}),
            email({entryId: 'OLD', receivedTime: '2026-09-01 09:00', attachmentNames: ['b.pdf']}),
        ],
    });
    registerOutlookTools(server, {bridge});
    const search = async args => answerOf(await call(server, 'search_outlook_inbox', {
        email_account: 'a@b.com', subject: '*offer*', folders: ['Clients'], limit: 2, ...args,
    }));
    const all = await search({});
    assert.deepEqual(bridge.calls.at(-1).args, [
        'a@b.com', {daysBack: 60, subjectLike: '*offer*', includeFolders: ['Clients'], includeBody: false},
    ]);
    assert.deepEqual([all.count, all.truncated], [3, true]);
    assert.deepEqual(all.matches.map(m => m.entryId), ['NEW', 'MID']);
    assert.ok(!('body' in all.matches[0]) && !('quoted' in all.matches[0]));
    const withFiles = await search({with_attachments: true});
    assert.deepEqual([withFiles.count, withFiles.truncated], [2, false], 'the limit is on the ones wanted');
    assert.deepEqual(withFiles.matches.map(m => m.entryId), ['MID', 'OLD']);
});

test('search_outlook_inbox says a folder may not be there when nothing in the ones named matched', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {bridge: fakeBridge({searchInbox: (_account, {includeFolders}) => includeFolders?.includes('Clients') ? [email({})] : []})});
    const noteOf = async folders => answerOf(await call(server, 'search_outlook_inbox', {
        email_account: 'a@b.com',
        folders
    })).note;
    assert.match(await noteOf(['Nowhere']), /list_outlook_inbox_folders/);
    for (const folders of [['Clients'], [], undefined]) assert.equal(await noteOf(folders), undefined);
});

test('search_outlook_inbox caps bodies when asked for them', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({searchInbox: [email({body: 'x'.repeat(60), quoted: 'y'.repeat(90)})]});
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'search_outlook_inbox', {
        email_account: 'a@b.com',
        include_body: true,
        max_body_chars: 100
    });
    const [match] = JSON.parse(result.content[0].text).matches;
    assert.equal(match.body, `${'x'.repeat(60)}\n\n${'y'.repeat(38)}`, 'its whole text, the quoted thread too');
    assert.equal(match.bodyTruncated, true);
});

test('read_selected_outlook_email splits the new text from the quoted thread', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        readSelectedEmail: email({
            entryId: 'E1', storeId: 'S1', folderPath: '\\\\team@x.com\\[Gmail]\\Drafts',
            body: 'Yes, confirmed.', quoted: '-----Original Message-----\nFrom: us\nCan you confirm?',
        }),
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

test('list_outlook_inbox_folders lists the whole mailbox, or only the Inbox when that will do', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({listFolders: []});
    registerOutlookTools(server, {bridge});
    await call(server, 'list_outlook_inbox_folders', {email_account: 'a@b.com'});
    await call(server, 'list_outlook_inbox_folders', {email_account: 'a@b.com', inbox_only: true});
    assert.deepEqual(bridge.calls.map(({args}) => args), [['a@b.com', {inboxOnly: false}], ['a@b.com', {inboxOnly: true}]]);
});

test('outlook_bounces lists without changing anything, cleans only when asked, and reports sends', async () => {
    const server = recordingServer();
    const stuck = {entryId: 'B2', subject: 'Undeliverable: s', error: 'no item with that entry id in this account'};
    const bridge = fakeBridge({
        listBounces: [{entryId: 'B1'}, {entryId: 'B2'}],
        deleteEmails: {emails: [{entryId: 'B1'}], failed: [stuck]},
        readBounceReport: {sends: []},
    });
    registerOutlookTools(server, {bridge});
    const run = async args => answerOf(await call(server, 'outlook_bounces', {email_account: 'a@b.com', ...args}));

    const listed = await run({action: 'list'});
    assert.deepEqual(bridge.calls.splice(0), [{name: 'listBounces', args: ['a@b.com', {daysBack: 30}]}]);
    assert.deepEqual([listed.dryRun, listed.matchedCount, listed.deletedCount, listed.failed], [true, 2, 0, []]);

    const cleaned = await run({action: 'clean', days_back: 7});
    assert.deepEqual(bridge.calls.splice(0), [
        {name: 'listBounces', args: ['a@b.com', {daysBack: 7}]},
        {name: 'deleteEmails', args: ['a@b.com', ['B1', 'B2']]},
    ], 'exactly the ones listed go');
    assert.deepEqual([cleaned.dryRun, cleaned.matchedCount, cleaned.deletedCount, cleaned.failed], [false, 2, 1, [stuck]]);

    await run({action: 'report'});
    assert.deepEqual(bridge.calls, [{name: 'readBounceReport', args: ['a@b.com', {daysBack: 30}]}]);
});

test('delete_outlook_emails needs the ids it deletes, and says when it only tried', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({deleteEmails: {emails: [{entryId: 'E1', subject: 's', folderPath: 'f'}], failed: []}});
    registerOutlookTools(server, {bridge});
    const {inputSchema} = server.tools.get('delete_outlook_emails').config;
    assert.throws(() => inputSchema.parse({email_account: 'a@b.com'}));
    assert.throws(() => inputSchema.parse({email_account: 'a@b.com', entry_ids: []}));
    const args = {email_account: 'a@b.com', entry_ids: ['E1']};
    const tried = answerOf(await call(server, 'delete_outlook_emails', {...args, dry_run: true}));
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', ['E1'], {dryRun: true}]);
    assert.deepEqual(tried.emails, [{entryId: 'E1', subject: 's', folderPath: 'f'}]);
    assert.match(tried.note, /nothing was deleted/);
    const done = answerOf(await call(server, 'delete_outlook_emails', args));
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', ['E1'], {dryRun: false}]);
    assert.match(done.note, /recoverable from there/);
});

test('outlook_drafts lists the newest drafts, says how many there are, and shows the start of each', async () => {
    const server = recordingServer();
    const draft = (entryId, body, quoted = '') => ({
        entryId,
        subject: 'RE: Rates',
        to: 'Jo',
        folderPath: 'Drafts',
        body,
        quoted
    });
    const bridge = fakeBridge({
        listDrafts: [draft('D1', 'Hello,\r\n\r\n1. Overweight?', 'From: Jo\nSent: Monday'), draft('D2', 'Hello,'), draft('D3', 'x')],
    });
    registerOutlookTools(server, {bridge});
    const list = async args => answerOf(await call(server, 'outlook_drafts', {
        action: 'list',
        email_account: 'a@b.com', ...args
    }));
    const listed = await list({limit: 2, preview_chars: 21});
    assert.deepEqual(bridge.calls.at(-1), {name: 'listDrafts', args: ['a@b.com', {includeBody: true}]});
    assert.deepEqual([listed.count, listed.truncated], [3, true]);
    assert.deepEqual(listed.drafts.map(d => [d.entryId, d.bodyPreview, d.bodyTruncated]), [
        ['D1', 'Hello, 1. Overweight?', true], ['D2', 'Hello,', false],
    ]);
    assert.ok(!('body' in listed.drafts[0]) && !('quoted' in listed.drafts[0]));
    const bare = await list({preview_chars: 0});
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', {includeBody: false}]);
    assert.deepEqual([bare.count, bare.truncated, 'bodyPreview' in bare.drafts[0]], [3, false, false]);
});

test('send_all_drafts sends every draft there is, not only as many as a listing shows', async () => {
    const server = recordingServer();
    const drafts = Array.from({length: 150}, (_, i) => ({entryId: `D${i}`}));
    const bridge = fakeBridge({
        listDrafts: drafts,
        sendDrafts: (_account, ids) => ({sent: ids.length, failed: []}),
    });
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'send_all_drafts', {email_account: 'a@b.com'});
    assert.deepEqual(bridge.calls.at(-1), {name: 'sendDrafts', args: ['a@b.com', drafts.map(draft => draft.entryId)]});
    assert.deepEqual(answerOf(result), {sent: 150, failed: []});
});

test('a bridge failure comes back as an error result carrying its code', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: fakeBridge({
            listEmails: () => {
                throw new OutlookError('ACCOUNT_NOT_FOUND', 'No mailbox matches nobody@x.com.');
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
    for (const [name, action] of [['outlook_drafts', 'delete'], ['outlook_drafts', 'send']]) {
        const result = await call(server, name, {action, email_account: 'a@b.com'});
        assert.equal(result.isError, true, `${name} ${action}`);
        assert.match(result.content[0].text, /^\[INVALID_REQUEST\] .*entry_ids/);
    }
    assert.equal(bridge.calls.length, 0);
});

test('reply_outlook_email reports the id of a reply it saved silently', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({
        replyToEmail: {to: 'jo@x.com', subject: 'RE: Offer', repliedToSender: 'jo@x.com', draftEntryId: 'D1'},
    });
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'reply_outlook_email', {
        email_account: 'a@b.com', entry_id: 'E1', store_id: 'S1', html_body: 'b', open_draft_window: false,
    });
    const [account, replyTo, params] = bridge.calls.at(-1).args;
    assert.deepEqual([account, replyTo], ['a@b.com', {entryId: 'E1', storeId: 'S1'}]);
    assert.equal(params.as, 'draft');
    const payload = JSON.parse(result.content[0].text);
    assert.equal(payload.draftEntryId, 'D1', 'the id outlook_drafts takes');
    assert.equal(payload.status, 'draft saved silently to the Drafts folder');
    assert.match(server.tools.get('reply_outlook_email').config.description, /draftEntryId/);
});

test('reply_outlook_email replies from HTML or from a template, and refuses neither, both or a mix', async () => {
    const server = recordingServer();
    const bridge = fakeBridge({replyToEmail: {draftEntryId: ''}});
    registerOutlookTools(server, {bridge});
    const reply = args => call(server, 'reply_outlook_email', {email_account: 'a@b.com', entry_id: 'E1', ...args});

    await reply({
        template_subject: 'RateReply',
        template_section: 'QUOTE',
        template_placeholders: {NOTE: 'x'},
        signature: 'Work'
    });
    assert.deepEqual(bridge.calls.splice(0)[0].args[2], {
        template: {subject: 'RateReply', section: 'QUOTE', placeholders: {NOTE: 'x'}},
        signatureName: 'Work',
        as: 'window',
    });
    await reply({html_body: '<p>b</p>', template_placeholders: {}});
    assert.equal(bridge.calls.splice(0)[0].args[2].htmlBody, '<p>b</p>');

    for (const args of [
        {}, {html_body: 'b', template_subject: 'RateReply'}, {html_body: 'b', template_section: 'QUOTE'},
        {html_body: 'Hi {{NAME}}', template_placeholders: {NAME: 'Jo'}},
    ]) {
        const result = await reply(args);
        assert.equal(result.isError, true, JSON.stringify(args));
        assert.match(result.content[0].text, /^\[INVALID_REQUEST\] Provide html_body, or template_subject/);
    }
    assert.equal(bridge.calls.length, 0);
});

test('outlook_templates lists without bodies unless asked, and saves into the one folder', async () => {
    const server = recordingServer();
    const template = {
        entryId: 'T1',
        subject: 'RateReply',
        sections: ['QUOTE'],
        placeholders: ['SIGNATURE'],
        lastModified: ''
    };
    const bridge = fakeBridge({
        listTemplates: [{...template, htmlBody: '<p>x</p>'}],
        saveTemplate: {folderPath: '\\\\a@b.com\\Templates', folderCreated: true},
    });
    registerOutlookTools(server, {bridge});
    const templates = args => call(server, 'outlook_templates', {email_account: 'a@b.com', ...args});

    assert.deepEqual(answerOf(await templates({action: 'list'})), [template]);
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', undefined]);
    assert.deepEqual(answerOf(await templates({
        action: 'list',
        subject: 'RateReply',
        include_body: true
    })), [{...template, htmlBody: '<p>x</p>', bodyTruncated: false}]);
    assert.deepEqual(bridge.calls.at(-1).args, ['a@b.com', 'RateReply']);

    const saved = await templates({action: 'save', subject: 'New', html_body: '<p>n</p>'});
    assert.deepEqual(bridge.calls.at(-1), {
        name: 'saveTemplate',
        args: ['a@b.com', {subject: 'New', htmlBody: '<p>n</p>'}]
    });
    assert.equal(saved.content[0].text, 'Template "New" saved to \\\\a@b.com\\Templates (folder created).');
});

test('outlook_templates cuts a body longer than it could save, and says so', async () => {
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: fakeBridge({
            listTemplates: [{
                subject: 'Long',
                htmlBody: 'x'.repeat(200_001)
            }]
        })
    });
    const [long] = answerOf(await call(server, 'outlook_templates', {
        action: 'list',
        email_account: 'a@b.com',
        include_body: true
    }));
    assert.deepEqual([long.htmlBody.length, long.bodyTruncated], [200_000, true]);
});

test('of two attachments with one name, each can be read', async () => {
    const files = ['first bill', 'second bill'].map(contents => writeTemp('HBL.txt', contents));
    const server = recordingServer();
    // As the bridge does it: a name given twice is each of the two in turn.
    const bridge = fakeBridge({
        readEmail: email({attachmentNames: ['HBL.txt', 'other.pdf', 'HBL.txt']}),
        saveEmailAttachments: (_email, names) => names.map((fileName, i) => ({
            path: files[i],
            fileName,
            subject: 's',
            senderEmail: 'jo@x.com'
        })),
    });
    registerOutlookTools(server, {bridge});
    const which = {entry_id: 'E1', file_name: 'HBL.txt'};
    assert.equal(answerOf(await call(server, 'read_outlook_attachment', which)).text, 'first bill');
    assert.deepEqual(bridge.calls, [{
        name: 'saveEmailAttachments',
        args: [{entryId: 'E1', storeId: undefined}, ['HBL.txt']]
    }]);
    assert.equal(answerOf(await call(server, 'read_outlook_attachment', {
        ...which,
        occurrence: 2
    })).text, 'second bill');
    assert.equal((await call(server, 'save_outlook_attachment', {...which, occurrence: 2})).content[0].text, files[1]);
    const third = await call(server, 'read_outlook_attachment', {...which, occurrence: 3});
    assert.equal(third.isError, true, 'not the first one again');
    assert.match(third.content[0].text, /^\[NOT_FOUND\] The email has 2 attachment/);
});

test('read_outlook_attachment returns an image as an image block beside its metadata', async () => {
    const file = writeTemp('scan.png', 'png bytes');
    const server = recordingServer();
    const bridge = fakeBridge({
        saveEmailAttachments: [{
            path: file,
            fileName: 'scan.png',
            subject: 'Scan',
            senderName: '',
            senderEmail: 's@x.com',
            receivedTime: ''
        }],
    });
    registerOutlookTools(server, {bridge});
    const result = await call(server, 'read_outlook_attachment', {
        entry_id: 'E1',
        store_id: 'S1',
        file_name: 'scan.png'
    });
    assert.deepEqual(bridge.calls.at(-1).args, [{entryId: 'E1', storeId: 'S1'}, ['scan.png']]);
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
            saveEmailAttachments: () => {
                throw new OutlookError('NOT_FOUND', "Attachment 'x.pdf' not found.", {kind: 'attachment'});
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
        if (new URL(url).pathname === '/token') return Response.json({access_token: 'token', expires_in: 3600});
        if (new URL(url).pathname.endsWith('/drafts/send')) {
            sent.push(JSON.parse(body).id);
            if (sent.length === 2) cancel.abort();
            return Response.json({id: 'M1'});
        }
        return Response.json({drafts: ['D1', 'D2', 'D3', 'D4'].map(id => ({id, message: {id: `M-${id}`}}))});
    });
    const server = recordingServer();
    registerOutlookTools(server, {bridge: gmailBridge('a@b.com')});
    const result = await call(server, 'outlook_drafts', {
        action: 'send', email_account: 'a@b.com', entry_ids: ['D1', 'D2', 'D3', 'D4'],
    }, cancel.signal);
    assert.deepEqual(sent, ['D1', 'D2']);
    assert.match(result.content[0].text, /^\[ABORTED\] /);
});

test('one call\'s cancel leaves the others be', async () => {
    const signals = [];
    const server = recordingServer();
    registerOutlookTools(server, {
        bridge: {
            withOptions: ({signal}) => {
                signals.push(signal);
                return {getAccounts: async () => ['a@b.com']};
            },
        },
    });
    const client = new AbortController();
    await call(server, 'get_outlook_accounts', {}, client.signal);
    await call(server, 'get_outlook_accounts');
    client.abort();
    assert.deepEqual(signals.map(signal => signal.aborted), [true, false]);
});

test('list_outlook_signatures says which to use: the sending address\'s own where they are named by address', async () => {
    const noteFor = async names => {
        const server = recordingServer();
        registerOutlookTools(server, {bridge: fakeBridge({listSignatures: names})});
        return JSON.parse((await call(server, 'list_outlook_signatures')).content[0].text).note;
    };
    assert.match(await noteFor([]), /^No signatures found/);
    assert.match(await noteFor(['Work']), /use it without asking/);
    assert.match(await noteFor(['Work', 'a@b.com']), /ask the user which one/);
    for (const names of [['a@b.com', 'c@d.com'], ['c@d.com']]) {
        assert.match(await noteFor(names), /the one for the address you are sending from, and if there is none, ask/, 'even when there is only one');
    }
});

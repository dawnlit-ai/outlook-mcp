// Reading and organizing a mailbox: accounts, listing and searching mail, one
// email's full body, the email selected in Outlook, folder discovery, and
// filing mail into folders.
import { z } from 'zod';
import { type InboxSearchMatch, InvalidRequestError, splitQuotedOriginal } from '@dawnlit/outlook-bridge';
import { json } from '../results';
import type { ToolContext } from './context';
import { ENTRY_ID, STORE_ID } from './params';

const EMAIL_ACCOUNT = z.string().describe('Outlook email account address (from get_outlook_accounts)');

/**
 * A subject regex from a tool argument: case-insensitive, and INVALID_REQUEST when it doesn't compile.
 * Unicode mode, because .NET reads `\p{L}` as a letter class with no flag at all, and JavaScript only
 * with `u` — which the bridge keeps on macOS since 2.1 — so the pattern means the same on both.
 */
function subjectRegExp(source: string | undefined): RegExp | undefined {
    if (!source) return undefined;
    try {
        return new RegExp(source, 'iu');
    } catch (error) {
        throw new InvalidRequestError(`subject_regex is not a valid regular expression: ${(error as Error).message}`);
    }
}

/** A search match as the tool returns it: the body only when asked for, and capped. */
function searchRow(match: InboxSearchMatch, maxBodyChars: number | null) {
    const row = {
        entryId: match.entryId,
        storeId: match.storeId,
        subject: match.subject,
        senderName: match.senderName,
        senderEmail: match.senderEmail,
        receivedTime: match.receivedTime,
        attachmentNames: match.attachmentNames,
        folderPath: match.folderPath,
    };
    if (maxBodyChars === null) return row;
    return {...row, body: match.body.slice(0, maxBodyChars), bodyTruncated: match.body.length > maxBodyChars};
}

export function registerInboxTools({server, add, handler}: ToolContext): void {
    add('get_outlook_accounts', 'read', () => server.registerTool('get_outlook_accounts', {
        title: 'List Outlook accounts',
        description:
            'List the mailboxes these tools reach, as email addresses: those in the Outlook profile on this machine or, where the server is connected to Gmail instead, the Gmail ones signed in to. ' +
            'Every other Outlook tool takes one of these as `email_account`, and works the same on both unless it says otherwise.',
        inputSchema: z.object({}),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async (_args, bridge) => json(await bridge.getOutlookAccounts()))));

    add('list_outlook_inbox', 'read', () => server.registerTool('list_outlook_inbox', {
        title: 'List Outlook mail',
        description:
            'List recent emails from an Outlook mailbox, newest first: metadata, a short body preview, and attachment NAMES (nothing is downloaded — use read_outlook_attachment or save_outlook_attachment for those). ' +
            'By default it reads the Inbox ROOT only: mail already filed into a subfolder is invisible until you pass `folder`.',
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            days_back: z.number().int().min(1).max(3650).describe('How many days back to read (default 60)').default(60),
            limit: z.number().int().min(1).max(500).describe('Maximum emails to return, newest first (default 50)').default(50),
            folder: z.string().max(300).describe(
                "Read ONE folder instead of the Inbox root. Either (a) a folder under the Inbox — a bare name ('Invoices') or a relative path ('Invoices\\2026'); (b) a folderPath list_outlook_inbox_folders printed, which is the way to a folder beside the Inbox; or (c) a well-known folder — 'Sent Items', 'Drafts', 'Deleted Items', 'Junk Email', 'Outbox' — optionally with a path under it ('Deleted Items\\2026'). " +
                "⭐ 'Sent Items' is how to answer \"has this already gone out?\". In Sent Items, Outbox and Drafts, `senderName`/`senderEmail` carry the RECIPIENT, since outgoing mail has no meaningful sender of its own. " +
                "A well-known name wins over a user folder of the same name — reach that one as 'Inbox\\Drafts'. Only the named folder is read, not its subfolders. Each row echoes `folderPath`; an unknown folder fails and lists the folders there are.",
            ).optional(),
            preview_chars: z.number().int().min(0).max(5000).describe('Characters of plain-text body preview per email (default 600; 0 skips bodies for a faster listing)').default(600),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({email_account, days_back, limit, folder, preview_chars}, bridge) => json(
        await bridge.readInboxEmails(email_account, {
            daysBack: days_back,
            limit,
            folder,
            previewChars: preview_chars
        }),
    ))));

    add('read_outlook_email_body', 'read', () => server.registerTool('read_outlook_email_body', {
        title: 'Read an Outlook email',
        description:
            "Read ONE email's full plain-text body, when a listing's preview isn't enough. Returns the sender's own text with the quoted thread split off, plus the resolved subject and sender so you can confirm it's the email you meant. " +
            'Plain text, not HTML: an HTML table\'s rows flatten, so read tabular figures from an attachment (read_outlook_attachment) where there is one.',
        inputSchema: z.object({
            entry_id: ENTRY_ID,
            store_id: STORE_ID,
            max_chars: z.number().int().min(500).max(100000).describe('Cap on the returned body (default 8000); `truncated` and `bodyLength` report when it bit').default(8000),
            include_quoted: z.boolean().describe('Also return the quoted thread below the reply (default false). `quotedLength` reports its size either way.').default(false),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({entry_id, store_id, max_chars, include_quoted}, bridge) => json(
        await bridge.readEmailBody({entryId: entry_id, storeId: store_id}, {
            maxChars: max_chars,
            includeQuoted: include_quoted
        }),
    ))));

    add('search_outlook_inbox', 'read', () => server.registerTool('search_outlook_inbox', {
        title: 'Search Outlook mail',
        description:
            "Search an account's Inbox AND every folder under it by subject, date window, attachments and folder — where list_outlook_inbox reads one folder at a time. " +
            'Use it whenever mail may already be filed into subfolders, or to find every message of a thread wherever it now sits. Sent Items, Drafts, Deleted Items, Junk and the Outbox are never searched, nor is a folder beside the Inbox: read those one at a time with list_outlook_inbox. ' +
            'Returns matches newest first with entryId, storeId, subject, sender, receivedTime, attachment NAMES and folderPath; bodies only when asked for. `count` is how many matched in all.',
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            days_back: z.number().int().min(1).max(3650).describe('How many days back to search (default 60). The whole tree is walked, so a wide window on a big mailbox is slow.').default(60),
            subject: z.string().max(300).describe("Subject glob, case-insensitive: `*` matches any run and `?` one character, so '*invoice*' is any subject containing it. Without a `*` the whole subject has to match.").optional(),
            subject_regex: z.string().max(500).describe("A regular expression tested against each subject, case-insensitively, for what a glob can't say ('quote|estimate'). Read in Unicode mode, so \\p{L}-style classes work on Windows and macOS alike; keep to syntax JavaScript and .NET share.").optional(),
            exclude_replies: z.boolean().describe('Leave out subjects that start with a reply or forward prefix (RE:, FW:, AW:, 回复:, …). Default false.').default(false),
            with_attachments: z.boolean().describe('Only mail with at least one attachment. Default false.').default(false),
            folders: z.array(z.string().max(300)).max(100).describe("Search only these folders under the Inbox, by bare name or the folderPath list_outlook_inbox_folders prints, case-insensitively. Matched exactly: naming a folder doesn't bring its subfolders, and the Inbox itself is searched only when named. Omit to search everything.").optional(),
            exclude_folders: z.array(z.string().max(300)).max(100).describe('Folders to leave out, named the same way. Each takes its whole subtree with it.').optional(),
            include_body: z.boolean().describe("Also return each match's plain-text body, capped at max_body_chars. Default false: a search is much faster without.").default(false),
            max_body_chars: z.number().int().min(100).max(20000).describe('include_body only: characters of body per match (default 2000); `bodyTruncated` says when it bit.').default(2000),
            limit: z.number().int().min(1).max(500).describe('Maximum matches returned, newest first (default 50).').default(50),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async (args, bridge) => {
        const matches = await bridge.searchInboxByFilter(args.email_account, {
            daysBack: args.days_back,
            subjectLike: args.subject,
            subjectPattern: subjectRegExp(args.subject_regex),
            excludeReplies: args.exclude_replies,
            requireAttachment: args.with_attachments,
            includeFolders: args.folders,
            excludeFolders: args.exclude_folders,
            includeBody: args.include_body,
        });
        // The walk returns folder by folder; newest first is what a reader expects.
        const newest = [...matches].sort((a, b) => b.receivedTime.localeCompare(a.receivedTime));
        return json({
            count: matches.length,
            truncated: matches.length > args.limit,
            matches: newest.slice(0, args.limit).map(match => searchRow(match, args.include_body ? args.max_body_chars : null)),
        });
    })));

    add('read_selected_outlook_email', 'read', () => server.registerTool('read_selected_outlook_email', {
        title: 'Read the selected Outlook email',
        description:
            "Read the email the user has selected, or has open, in Outlook on this machine — for 'this email' or 'the one I have open'. No account or id needed. " +
            "Returns its entryId and storeId (pass both to the other tools to act on it), the folderPath it sits in — whose first segment names its mailbox — subject, sender, receivedTime, attachment NAMES, and the sender's own text with the quoted thread split off. " +
            'Fails if nothing is selected or the selection is not an email. Outlook only: Gmail cannot say which email is open, so there, ask which one and search for it.',
        inputSchema: z.object({
            max_chars: z.number().int().min(500).max(100000).describe('Cap on the returned body (default 8000); `truncated` and `bodyLength` report when it bit').default(8000),
            include_quoted: z.boolean().describe('Also return the quoted thread below the new text (default false). `quotedLength` reports its size either way.').default(false),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({max_chars, include_quoted}, bridge) => {
        const email = await bridge.readSelectedEmail();
        const {body, quoted, separator} = splitQuotedOriginal(email.body);
        return json({
            entryId: email.entryId,
            storeId: email.storeId,
            subject: email.subject,
            senderName: email.senderName,
            senderEmail: email.senderEmail,
            receivedTime: email.receivedTime,
            attachmentNames: email.attachmentNames,
            folderPath: email.folderPath,
            body: body.slice(0, max_chars),
            truncated: body.length > max_chars,
            bodyLength: body.length,
            quoteSeparator: separator,
            quotedLength: quoted.length,
            quotedOriginal: include_quoted ? quoted.slice(0, max_chars) : '',
        });
    })));

    add('list_outlook_inbox_folders', 'read', () => server.registerTool('list_outlook_inbox_folders', {
        title: 'List Outlook folders',
        description:
            "List an account's mail folders, with item counts: the ones under its Inbox or, with from 'mailbox', every one it has. Use it to find where mail is filed, and before move_outlook_emails to find — and show the user — the destination. " +
            "A folder missing from the first list may be beside the Inbox, as most Gmail labels are: list again from 'mailbox' before taking it not to exist.",
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            from: z.enum(['inbox', 'mailbox']).describe("Where to start: 'inbox' (default) = the folders under the Inbox. 'mailbox' = those at the top of the mailbox, the Inbox and Sent Items among them, and the folders under each.").default('inbox'),
            max_depth: z.number().int().min(1).max(10).describe('How many levels to list from where it starts (default 2)').default(2),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({email_account, from, max_depth}, bridge) => json(
        await bridge.listInboxFolders(email_account, {from, maxDepth: max_depth}),
    ))));

    add('move_outlook_emails', 'write', () => server.registerTool('move_outlook_emails', {
        title: 'Move Outlook emails',
        description:
            "Move emails (by entryId) into a folder of the account — how processed mail gets filed. ⭐ Moving to 'Deleted Items' is also the right way to get an email out of the way: it stays recoverable there, so prefer it to delete_outlook_emails for anything but a draft. " +
            'IMPORTANT: moving someone\'s mail is a visible bulk action — find the destination with list_outlook_inbox_folders, tell the user exactly what would move where, and get their confirmation BEFORE calling. ' +
            'Only the account\'s own mail is moved: an id that resolves to mail in a DIFFERENT mailbox stays where it is and comes back as that email\'s failure. ' +
            'Moving usually gives an email a new entryId, and leaves the old one stale: `movedEmails` pairs each id you passed with the newEntryId to use from now on (\'\' if Outlook didn\'t say — list the folder for it). Also returns the resolved folderPath, whether it was created, the count moved, and any per-email failures.',
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            entry_ids: z.array(z.string()).min(1).max(100).describe('entryIds of the emails to move (max 100 per call)'),
            folder_name: z.string().max(300).describe("Destination: a folder under the Inbox by name ('Invoices') or path ('Invoices\\2026'); a full folderPath, as list_outlook_inbox_folders prints it, which also reaches a folder beside the Inbox ('\\\\me@example.com\\Processed'); or a well-known folder — 'Deleted Items', 'Junk Email', 'Drafts', 'Sent Items' — optionally with a path under it. A well-known name wins over a user folder of the same name; write 'Inbox\\Drafts' for that one."),
            create_if_missing: z.boolean().describe("Create the destination when absent — the whole missing chain, so a nested path is one call (default false). Ask the user first: a mistyped path becomes a real folder instead of an error.").default(false),
        }),
        annotations: {readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false},
    }, handler(async ({email_account, entry_ids, folder_name, create_if_missing}, bridge) => json(
        await bridge.moveOutlookEmails(email_account, entry_ids, folder_name, {createIfMissing: create_if_missing}),
    ))));
}

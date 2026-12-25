// Reading and organizing a mailbox: accounts, listing and searching mail, one
// email's full body, the email selected in Outlook, folder discovery, and
// filing mail into folders.
import { z } from 'zod';
import type { Email } from '@dawnlit/outlook-bridge';
import { json } from '../results';
import type { ToolContext } from './context';
import { bodyPreview, ENTRY_ID, STORE_ID } from './params';

const EMAIL_ACCOUNT = z.string().describe('Outlook email account address (from get_outlook_accounts)');

/** An email's details, and its text in one piece: the sender's own, then the thread it quotes. */
function inOnePiece({body, quoted, ...about}: Email) {
    return {about, text: quoted ? `${body}\n\n${quoted}` : body};
}

/** A listing's row. */
function listingRow(email: Email, previewChars: number) {
    const {about, text} = inOnePiece(email);
    return {...about, attachmentCount: about.attachmentNames.length, ...bodyPreview(text, previewChars)};
}

/** A search match's row: its text only when asked for, and capped. */
function searchRow(email: Email, maxBodyChars: number | null) {
    const {about, text} = inOnePiece(email);
    if (maxBodyChars === null) return about;
    return {...about, body: text.slice(0, maxBodyChars), bodyTruncated: text.length > maxBodyChars};
}

/**
 * One email read whole: the sender's own text, and the thread it quotes only when
 * asked for, so that a figure from an earlier message isn't taken for this sender's.
 */
function wholeEmail({body, quoted, ...about}: Email, maxChars: number, includeQuoted: boolean) {
    return {
        ...about,
        attachmentCount: about.attachmentNames.length,
        body: body.slice(0, maxChars),
        truncated: body.length > maxChars,
        bodyLength: body.length,
        quotedLength: quoted.length,
        quotedOriginal: includeQuoted ? quoted.slice(0, maxChars) : '',
    };
}

export function registerInboxTools({server, add, handler}: ToolContext): void {
    add('get_outlook_accounts', 'read', () => server.registerTool('get_outlook_accounts', {
        title: 'List Outlook accounts',
        description:
            'List the mailboxes these tools reach, as email addresses: those in the Outlook profile on this machine or, where the server is connected to Gmail instead, the Gmail ones signed in to. ' +
            'Every other Outlook tool takes one of these as `email_account`, and works the same on both unless it says otherwise.',
        inputSchema: z.object({}),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async (_args, bridge) => json(await bridge.getAccounts()))));

    add('list_outlook_inbox', 'read', () => server.registerTool('list_outlook_inbox', {
        title: 'List Outlook mail',
        description:
            'List recent emails from an Outlook mailbox, newest first: metadata, the start of the body, and attachment NAMES (nothing is downloaded — use read_outlook_attachment or save_outlook_attachment for those). ' +
            'By default it reads the Inbox ROOT only: mail already filed into a subfolder is invisible until you pass `folder`.',
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            days_back: z.number().int().min(1).max(3650).describe('How many days back to read (default 60)').default(60),
            limit: z.number().int().min(1).max(500).describe('Maximum emails to return, newest first (default 50)').default(50),
            folder: z.string().max(300).describe(
                "Read ONE folder instead of the Inbox root, by its path: (a) from the Inbox down ('Invoices', 'Invoices\\2026'); (b) whole, as list_outlook_inbox_folders prints it, which is the way to a folder beside the Inbox; or (c) a well-known folder — 'Sent Items', 'Drafts', 'Deleted Items', 'Junk Email', 'Outbox' — optionally with a path under it ('Deleted Items\\2026'). A nested folder isn't found by its name alone. " +
                "⭐ 'Sent Items' is how to answer \"has this already gone out?\". In Sent Items, Outbox and Drafts, `senderName`/`senderEmail` carry the RECIPIENT, since outgoing mail has no meaningful sender of its own. " +
                "A well-known name wins over a user folder of the same name — reach that one as 'Inbox\\Drafts'. Only the named folder is read, not its subfolders. Each row echoes `folderPath`; an unknown folder fails and lists the folders there are.",
            ).optional(),
            preview_chars: z.number().int().min(0).max(5000).describe('Characters of plain-text body preview per email (default 600; 0 skips bodies for a faster listing). `bodyTruncated` says when there is more: read_outlook_email_body gives it.').default(600),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({email_account, days_back, limit, folder, preview_chars}, bridge) => {
        const emails = await bridge.listEmails(email_account, {
            daysBack: days_back,
            limit,
            folder,
            includeBody: preview_chars > 0,
        });
        return json(emails.map(email => listingRow(email, preview_chars)));
    })));

    add('read_outlook_email_body', 'read', () => server.registerTool('read_outlook_email_body', {
        title: 'Read an Outlook email',
        description:
            "Read ONE email's full plain-text body, when a listing's preview isn't enough. Returns the sender's own text with the quoted thread split off, plus the resolved subject and sender so you can confirm it's the email you meant. " +
            'Plain text, not HTML: an HTML table\'s rows flatten, so read tabular figures from an attachment (read_outlook_attachment) where there is one.',
        inputSchema: z.object({
            entry_id: ENTRY_ID,
            store_id: STORE_ID,
            max_chars: z.number().int().min(500).max(100000).describe('Cap on the returned body (default 8000); `truncated` and `bodyLength` report when it bit').default(8000),
            include_quoted: z.boolean().describe('Also return the quoted thread below the reply, held to max_chars as well (default false). `quotedLength` reports its size either way.').default(false),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({entry_id, store_id, max_chars, include_quoted}, bridge) => json(
        wholeEmail(await bridge.readEmail({entryId: entry_id, storeId: store_id}), max_chars, include_quoted),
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
            with_attachments: z.boolean().describe('Only mail with at least one attachment. Default false.').default(false),
            folders: z.array(z.string().max(300)).max(100).describe("Search only these folders under the Inbox, each by its path as list_outlook_inbox's `folder` takes it, case-insensitively: a nested one isn't found by its name alone, and one that isn't there is passed over. Naming a folder doesn't bring its subfolders, and the Inbox itself is searched only when named ('Inbox'). Omit to search everything.").optional(),
            include_body: z.boolean().describe("Also return each match's plain-text body, capped at max_body_chars. Default false: a search is much faster without.").default(false),
            max_body_chars: z.number().int().min(100).max(20000).describe('include_body only: characters of body per match (default 2000); `bodyTruncated` says when it bit.').default(2000),
            limit: z.number().int().min(1).max(500).describe('Maximum matches returned, newest first (default 50).').default(50),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async (args, bridge) => {
        const found = await bridge.searchInbox(args.email_account, {
            daysBack: args.days_back,
            subjectLike: args.subject,
            includeFolders: args.folders,
            includeBody: args.include_body,
        });
        const matches = args.with_attachments ? found.filter(email => email.attachmentNames.length > 0) : found;
        return json({
            count: matches.length,
            truncated: matches.length > args.limit,
            matches: matches.slice(0, args.limit).map(match => searchRow(match, args.include_body ? args.max_body_chars : null)),
            // Otherwise a wrong path reads the same as a folder with no such mail.
            note: args.folders?.length && found.length === 0
                ? "Nothing matched, and a folder that isn't there is passed over without an error: check each path against list_outlook_inbox_folders before taking there to be no such mail."
                : undefined,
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
            include_quoted: z.boolean().describe('Also return the quoted thread below the new text, held to max_chars as well (default false). `quotedLength` reports its size either way.').default(false),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({max_chars, include_quoted}, bridge) => json(
        wholeEmail(await bridge.readSelectedEmail(), max_chars, include_quoted),
    ))));

    add('list_outlook_inbox_folders', 'read', () => server.registerTool('list_outlook_inbox_folders', {
        title: 'List Outlook folders',
        description:
            "List every mail folder an account has, with item counts: the Inbox and the folders under it first, then those beside it, as Sent Items and most Gmail labels are. Use it to find where mail is filed, and before move_outlook_emails to find — and show the user — the destination. " +
            'Each folder comes before the ones under it, and `depth` is 1 at the top of the mailbox.',
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            inbox_only: z.boolean().describe('Only the Inbox and the folders under it (default false): much faster in a mailbox with many folders, so use it when mail filed under the Inbox is all you need').default(false),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({email_account, inbox_only}, bridge) => json(
        await bridge.listFolders(email_account, {inboxOnly: inbox_only}),
    ))));

    add('move_outlook_emails', 'write', () => server.registerTool('move_outlook_emails', {
        title: 'Move Outlook emails',
        description:
            "Move emails (by entryId) into a folder of the account — how processed mail gets filed. ⭐ Moving to 'Deleted Items' is also the right way to get an email out of the way: it stays recoverable there, so prefer it to delete_outlook_emails for anything but a draft. " +
            'IMPORTANT: moving someone\'s mail is a visible bulk action — find the destination with list_outlook_inbox_folders, tell the user exactly what would move where, and get their confirmation BEFORE calling. ' +
            'Only the account\'s own mail is moved: an id that resolves to mail in a DIFFERENT mailbox stays where it is and comes back as that email\'s failure. ' +
            'Moving usually gives an email a new entryId, and leaves the old one stale: `movedEmails` pairs each id you passed with the newEntryId to use from now on (\'\' if Outlook didn\'t say — list the folder for it). Also returns the resolved folderPath, whether it was created, and any per-email failures.',
        inputSchema: z.object({
            email_account: EMAIL_ACCOUNT,
            entry_ids: z.array(z.string()).min(1).max(100).describe('entryIds of the emails to move (max 100 per call)'),
            folder_name: z.string().max(300).describe("Destination, by its path: from the Inbox down ('Invoices', 'Invoices\\2026'); whole, as list_outlook_inbox_folders prints it, which also reaches a folder beside the Inbox ('\\\\me@example.com\\Processed'); or a well-known folder — 'Deleted Items', 'Junk Email', 'Drafts', 'Sent Items' — optionally with a path under it. A well-known name wins over a user folder of the same name; write 'Inbox\\Drafts' for that one."),
            create_if_missing: z.boolean().describe("Create the destination when absent — the whole missing chain, so a nested path is one call (default false). Ask the user first: a mistyped path becomes a real folder instead of an error.").default(false),
        }),
        annotations: {readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false},
    }, handler(async ({email_account, entry_ids, folder_name, create_if_missing}, bridge) => json(
        await bridge.moveEmails(email_account, entry_ids, folder_name, {createIfMissing: create_if_missing}),
    ))));
}

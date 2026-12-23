// Composing mail: replying (including from mailbox-stored templates), fresh
// sends, signature discovery, and the template emails themselves.
import { z } from 'zod';
import { InvalidRequestError } from '@dawnlit/outlook-bridge';
import { json, text } from '../results';
import type { ToolContext } from './context';

/** How a template email carries several variants — stated once, referenced by the tools that use it. */
const TEMPLATE_MECHANICS =
    'A template serving several kinds of reply holds each variant between [[SECTION]] ... [[/SECTION]] markers around one shared greeting and closing, with {{PLACEHOLDER}} where text is filled in (and {{SIGNATURE}} for a signature). reply_outlook_email resolves all of that itself.';

/** What happened to a reply, as `status` has always reported it. */
function replyStatus(sendImmediately: boolean, openDraftWindow: boolean): string {
    if (sendImmediately) return 'sent';
    return openDraftWindow ? 'draft opened for review' : 'draft saved silently to the Drafts folder';
}

/** What happened to a new email, as the tool has always reported it. */
function sendStatus(sendImmediately: boolean, openDraftWindow: boolean): string {
    if (sendImmediately) return 'Email sent.';
    return openDraftWindow ? 'Draft opened for review.' : 'Draft saved to the Drafts folder.';
}

/**
 * Which of the signatures there are to sign with. Gmail's are named by the address each
 * signs for. Outlook's belong to the machine, whatever they are called.
 */
function signatureNote(names: readonly string[]): string {
    if (names.length === 0) return 'No signatures found — ask the user what to sign with.';
    if (names.every(name => /^[^\s@]+@[^\s@]+$/.test(name))) {
        return 'Each signature is named by the address it signs for — use the one for the address you are sending from, and if there is none, ask the user what to sign with.';
    }
    return names.length === 1
        ? 'One signature configured — use it without asking.'
        : 'Several signatures configured — ask the user which one to use.';
}

export function registerComposeTools({server, readOnly, add, handler}: ToolContext): void {
    add('reply_outlook_email', 'write', () => server.registerTool('reply_outlook_email', {
        title: 'Reply to an Outlook email',
        description:
            "Reply to one email (by entry_id): a TRUE reply — your html_body above the quoted original, recipients and subject taken from the original, threaded in the recipient's mailbox. Prefer it to send_outlook_email whenever answering an email you've read. " +
            'Pass the store_id from the SAME listing row, and check the echoed repliedToSender is who you meant. ' +
            'For a templated reply, pass template_subject instead of html_body: the template\'s body, section, placeholders and signature are resolved here, so the template\'s HTML never passes through this call. ' +
            'IMPORTANT: preview the reply with the user before calling unless they approved a batch. send_immediately false + open_draft_window false saves a draft silently — the right choice for batches. ' +
            'A reply saved silently reports its draftEntryId (empty when the reply was sent or opened in a window): keep the ids of a batch, and send or delete exactly those with outlook_drafts rather than send_all_drafts, which sends whatever is in Drafts.',
        inputSchema: z.object({
            email_account: z.string().describe('Outlook email account address to reply as'),
            entry_id: z.string().describe('entryId of the email being replied to'),
            store_id: z.string().describe('storeId from the same listing row as entry_id').optional(),
            html_body: z.string().max(200000).describe('HTML inserted above the quoted original, used verbatim. Omit when using template_subject.').optional(),
            template_subject: z.string().max(300).describe("Reply with a template email found BY SUBJECT in the mailbox, instead of html_body. Confirm it exists first with outlook_templates (action 'list'). One of html_body / template_subject is required.").optional(),
            template_folder: z.string().max(300).describe("Folder holding the template (default 'Templates')").default('Templates'),
            template_section: z.string().max(60).describe('Which [[SECTION]] of the template to keep; the others and every marker are removed. Required when the template has sections — the call fails rather than send a body with markers in it. outlook_templates reports each template\'s sections.').optional(),
            template_placeholders: z.record(z.string(), z.string().max(50000)).describe('{{PLACEHOLDER}} → HTML to substitute, e.g. {"QUESTIONS": "line one<br>line two"}. Fails if a named placeholder isn\'t in the template.').optional(),
            signature: z.string().max(200).describe("Name of a signature (from list_outlook_signatures), images included. It fills the body's {{SIGNATURE}} placeholder — required when a template has one — or otherwise goes below your text.").optional(),
            send_immediately: z.boolean().describe('true sends now; false (default) stages a draft').default(false),
            open_draft_window: z.boolean().describe('Drafts only: true (default) opens a compose window; false saves silently to Drafts — use false for batches').default(true),
        }),
        annotations: {readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true},
    }, handler(async (args, bridge) => {
        if (!args.html_body && !args.template_subject) {
            throw new InvalidRequestError('Provide either html_body or template_subject.');
        }
        const result = await bridge.replyOutlookEmail({
            emailAccount: args.email_account,
            entryId: args.entry_id,
            storeId: args.store_id,
            htmlBody: args.html_body,
            templateSubject: args.template_subject,
            templateFolder: args.template_folder,
            templateSection: args.template_section,
            templatePlaceholders: args.template_placeholders,
            signatureName: args.signature,
            sendImmediately: args.send_immediately,
            openDraftWindow: args.open_draft_window,
        });
        return json({...result, status: replyStatus(args.send_immediately, args.open_draft_window)});
    })));

    add('send_outlook_email', 'write', () => server.registerTool('send_outlook_email', {
        title: 'Send an Outlook email',
        description:
            'Send a new email through Outlook, or stage it as a draft. IMPORTANT: before calling, show the user a preview (recipients, subject, a body summary, attachments) and get their confirmation; set send_immediately only when they explicitly ask to send without review. ' +
            'With send_immediately false (the default) the email is a DRAFT: it opens in a compose window, or — with open_draft_window false — is saved silently to Drafts, the right choice for a batch. ' +
            "A draft saved silently reports its entryId: keep the ids of a batch, and send or delete exactly those with outlook_drafts rather than send_all_drafts, which sends whatever is in Drafts. " +
            'To answer an email you have read, use reply_outlook_email instead.',
        inputSchema: z.object({
            email_account: z.string().describe('Outlook email account address to send from'),
            to: z.string().describe('Recipient addresses, separated by commas or semicolons'),
            cc: z.string().describe('CC addresses, separated by commas or semicolons').default(''),
            bcc: z.string().describe('BCC addresses, separated by commas or semicolons').default(''),
            subject: z.string().max(500).describe('Subject line'),
            html_body: z.string().max(200000).describe('HTML body'),
            attachment_path: z.string().max(1000).describe('Absolute path of one file to attach').optional(),
            attachment_paths: z.array(z.string().max(1000)).max(50).describe('Absolute paths of several files to attach').optional(),
            signature: z.string().max(200).describe("Name of a signature (from list_outlook_signatures) to sign with, images included: in the body's {{SIGNATURE}} placeholder if it has one, otherwise at the end. An email sent this way is signed only if you name one.").optional(),
            send_immediately: z.boolean().describe('true sends now; false (default) stages a draft').default(false),
            open_draft_window: z.boolean().describe('Drafts only: true (default) opens a compose window for review; false saves silently to Drafts — use false for batches').default(true),
        }),
        annotations: {readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true},
    }, handler(async (args, bridge) => {
        const {draftEntryId} = await bridge.sendOutlookEmail({
            emailAccount: args.email_account,
            to: args.to,
            cc: args.cc,
            bcc: args.bcc,
            subject: args.subject,
            htmlBody: args.html_body,
            attachments: [...(args.attachment_path ? [args.attachment_path] : []), ...(args.attachment_paths ?? [])],
            signatureName: args.signature,
            sendImmediately: args.send_immediately,
            openDraftWindow: args.open_draft_window,
        });
        const status = sendStatus(args.send_immediately, args.open_draft_window);
        // '' when the email was sent or opened in a window, which files nothing yet.
        return text(draftEntryId
            ? `${status} Its entryId is ${draftEntryId} — pass it to outlook_drafts to send or delete exactly this draft.`
            : status);
    })));

    add('list_outlook_signatures', 'read', () => server.registerTool('list_outlook_signatures', {
        title: 'List Outlook signatures',
        description:
            "List the names of the signatures set up, for the `signature` of reply_outlook_email and send_outlook_email. The `note` says which to use. " +
            "Gmail's are named by the address each signs for: use the one for the address you are sending from. " +
            "Outlook's belong to the machine, not to an account: exactly one means use it; several means ASK THE USER which to sign with, never inferring one from the sending address. " +
            'An empty list means no signature is set up: ask what to sign with rather than inventing a name. Names only — the signature itself is resolved when the email is composed.',
        inputSchema: z.object({}),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async (_args, bridge) => {
        const names = await bridge.listOutlookSignatures();
        return json({signatures: names, count: names.length, note: signatureNote(names)});
    })));

    const templateActions = readOnly ? (['list'] as const) : (['list', 'save'] as const);
    add('outlook_templates', 'read', () => server.registerTool('outlook_templates', {
        title: 'Outlook template emails',
        description:
            "Template emails kept in a mailbox folder (default 'Templates'): ordinary saved emails whose HTML bodies are reused as reply bodies. " +
            TEMPLATE_MECHANICS + ' ' +
            "'list' returns each template's subject, `sections` and `placeholders`. Template bodies are often Word-generated and run to tens of thousands of characters each, so the default include_body:false — subjects, sections, placeholders and a short preview — is what to use to confirm a template is intact. " +
            "Reply through reply_outlook_email's template_subject, which resolves the body itself; fetching a body (`subject` + include_body:true) is for inspecting a template that looks broken. " +
            "If the folder doesn't exist, 'list' returns folderFound:false with the mailbox's folder names — ask the user what to do rather than inventing wording. Images embedded in a template are removed from a returned htmlBody." +
            (readOnly ? '' : " 'save' adds a NEW template, creating the folder at the mailbox root if needed — only after the user has agreed; it never overwrites an existing one. In Outlook a template is edited like any other saved email; Gmail can't edit saved mail, so there, save the new wording and then delete the old template."),
        inputSchema: z.object({
            action: z.enum(templateActions).describe(readOnly
                ? "'list' = the folder's templates."
                : "'list' = the folder's templates (read-only). 'save' = add a new template; needs `subject` and `html_body`."),
            email_account: z.string().describe('Outlook email account address (the mailbox holding the templates)'),
            folder_name: z.string().max(300).describe("Folder holding the templates, searched case-insensitively up to 3 levels deep (default 'Templates')").default('Templates'),
            subject: z.string().max(300).describe("'list': only the template with this subject (case-insensitive) — use it whenever you need a body. 'save': the new template's subject, which is its name.").optional(),
            html_body: z.string().max(200000).describe("'save' only: the template's HTML body.").optional(),
            limit: z.number().int().min(1).max(200).describe("'list' only: maximum templates, most recently modified first (default 20)").default(20),
            include_body: z.boolean().describe("'list' only: false (default) returns subjects, sections, placeholders and a preview; true adds each full htmlBody — pair it with `subject`.").default(false),
        }),
        annotations: readOnly
            ? {readOnlyHint: true, idempotentHint: true, openWorldHint: false}
            : {readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false},
    }, handler(async ({action, email_account, folder_name, subject, html_body, limit, include_body}, bridge) => {
        if (action === 'list') {
            return json(await bridge.readTemplateEmails(email_account, {
                folder: folder_name,
                subject,
                limit,
                includeBody: include_body
            }));
        }
        if (!subject) throw new InvalidRequestError("action 'save' needs a `subject` — it names the template.");
        if (!html_body) throw new InvalidRequestError("action 'save' needs `html_body`.");
        const result = await bridge.saveTemplateEmail(email_account, {
            subject,
            htmlBody: html_body,
            folder: folder_name
        });
        return text(
            `Template "${subject}" saved to ${result.folderPath || folder_name}`
            + (result.folderCreated ? ' (folder created).' : '.'),
        );
    })));
}

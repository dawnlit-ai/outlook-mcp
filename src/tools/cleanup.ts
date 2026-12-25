// Deleting mail by id: the destructive operation that doesn't belong behind move
// or drafts' narrower gates.
import { z } from 'zod';
import { json } from '../results';
import type { ToolContext } from './context';

export function registerCleanupTools({server, add, handler}: ToolContext): void {
    add('delete_outlook_emails', 'write', () => server.registerTool('delete_outlook_emails', {
        title: 'Delete Outlook emails',
        description:
            '⚠️ DESTRUCTIVE. Delete mail by entryId from anywhere in an account, into Deleted Items (recoverable there). Mail already in Deleted Items stays there. ' +
            "REACH FOR SOMETHING ELSE FIRST: move_outlook_emails to 'Deleted Items' gets mail out of the way recoverably, and outlook_drafts (action 'delete') retracts drafts behind a gate that can touch nothing else. " +
            'An id that resolves to mail in a DIFFERENT mailbox is refused; any other goes, received and sent mail included. ' +
            '⭐ ALWAYS run with `dry_run: true` first: it resolves every id and reports the subject and folder it landed on WITHOUT deleting. An entryId is an unsafe key — a stale or wrong id can resolve to a DIFFERENT email, which is easy to do when replies share a subject. Show the user the dry-run output and get their confirmation before the real call. ' +
            "No tool empties Deleted Items: the user does that, in Outlook or in Gmail's Trash.",
        inputSchema: z.object({
            email_account: z.string().describe('Outlook email account address'),
            entry_ids: z.array(z.string()).min(1).max(100).describe('entryIds to delete (max 100 per call). Take them from a fresh listing — a stale id can resolve to a different email.'),
            dry_run: z.boolean().describe('Resolve and report what WOULD happen, deleting nothing. Run it before every real call and show the user the result.').default(false),
        }),
        annotations: {readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false},
    }, handler(async ({email_account, entry_ids, dry_run}, bridge) => json({
        ...await bridge.deleteEmails(email_account, entry_ids, {dryRun: dry_run}),
        note: dry_run
            ? 'Dry run — nothing was deleted. `emails` is what would be: check each `subject` and `folderPath` is the email you meant before running without dry_run.'
            : 'Deleted items are in Deleted Items, recoverable from there until purged.',
    }))));
}

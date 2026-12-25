// Attachments: saving one to disk, and reading one — extracted text, or the
// image itself.
import { z } from 'zod';
import { type OutlookBridge, OutlookError, type SavedAttachment } from '@dawnlit/outlook-bridge';
import { extractAttachmentContent } from '../attachmentContent';
import { contents, json, text } from '../results';
import type { ToolContext } from './context';
import { ENTRY_ID, STORE_ID } from './params';

const OCCURRENCE = z.number().int().min(1).max(50).describe('Which one, when attachmentNames has the same name more than once: 2 for the second (default 1)').default(1);

/** Save the attachment a call names. To the bridge, a name given twice is the two attachments that share it. */
async function saveNamed(bridge: OutlookBridge, {entry_id, store_id, file_name, occurrence}: {
    entry_id: string;
    store_id?: string;
    file_name: string;
    occurrence: number;
}): Promise<SavedAttachment> {
    const email = {entryId: entry_id, storeId: store_id};
    if (occurrence > 1) {
        // Asked for one more than there are, the bridge would give the first again.
        const count = (await bridge.readEmail(email)).attachmentNames.filter(name => name === file_name).length;
        if (count < occurrence) {
            throw new OutlookError('NOT_FOUND', `The email has ${count} attachment(s) named '${file_name}'.`, {kind: 'attachment'});
        }
    }
    const saved = await bridge.saveEmailAttachments(email, Array<string>(occurrence).fill(file_name));
    return saved[occurrence - 1];
}

// Both tools leave the mailbox as it is; they only write a copy of the file to a
// private scratch directory, which is why they count as reading tools.
export function registerAttachmentTools({server, add, handler}: ToolContext): void {
    add('save_outlook_attachment', 'read', () => server.registerTool('save_outlook_attachment', {
        title: 'Save an Outlook attachment',
        description: 'Save one attachment of an email to a private temporary directory and return the saved file\'s path. Pass the entry_id and store_id from the same listing row, and the file name exactly as the email\'s attachmentNames lists it.',
        inputSchema: z.object({
            entry_id: ENTRY_ID,
            file_name: z.string().max(500).describe("The attachment's file name (e.g. 'invoice.pdf'), from the email's attachmentNames"),
            store_id: STORE_ID,
            occurrence: OCCURRENCE,
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async (args, bridge) => text((await saveNamed(bridge, args)).path))));

    add('read_outlook_attachment', 'read', () => server.registerTool('read_outlook_attachment', {
        title: 'Read an Outlook attachment',
        description:
            "Open one attachment of an email and return its contents: the text of a PDF, a spreadsheet (.xlsx, one tab-separated row per line, figures as the sheet shows them and dates as YYYY-MM-DD) or a text file; a JPEG, PNG, GIF or WebP image as an inline image to look at directly. Another format, or an image too large to inline, comes back as a note with the saved file's path. " +
            'Pass the entry_id and store_id from the same listing row, and the file name from its attachmentNames. The result echoes the resolved email\'s subject and senderEmail: check they match the email you meant before relying on what you read, since replies in one thread share a subject.',
        inputSchema: z.object({
            entry_id: ENTRY_ID,
            file_name: z.string().max(500).describe("The attachment's file name, from the email's attachmentNames"),
            store_id: STORE_ID,
            occurrence: OCCURRENCE,
            max_chars: z.number().int().min(500).max(200000).describe('Maximum characters of extracted text to return (default 20000)').default(20000),
        }),
        annotations: {readOnlyHint: true, idempotentHint: true, openWorldHint: false},
    }, handler(async ({max_chars, ...which}, bridge) => {
        const saved = await saveNamed(bridge, which);
        const extracted = await extractAttachmentContent(saved.path);
        const about = {file: saved.path, subject: saved.subject, senderEmail: saved.senderEmail};

        if (extracted.type === 'image') {
            return contents(
                {
                    type: 'text',
                    text: JSON.stringify({...about, type: 'image', mimeType: extracted.mimeType}, null, 2)
                },
                {type: 'image', data: extracted.data, mimeType: extracted.mimeType},
            );
        }
        if (!extracted.text) {
            return json({...about, type: extracted.format, text: '', note: extracted.note});
        }
        const truncated = extracted.text.length > max_chars;
        return json({
            ...about,
            type: extracted.format,
            chars: extracted.text.length,
            truncated,
            text: truncated ? extracted.text.slice(0, max_chars) : extracted.text,
        });
    })));
}

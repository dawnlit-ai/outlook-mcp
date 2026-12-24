// What the tools share: the arguments that name one email, described once so that a
// model reads the same instruction wherever it meets the pair, and how a listing
// shows the start of a text.
import { z } from 'zod';

export const ENTRY_ID = z.string().describe('The email\'s entryId, from the listing row that found it');
export const STORE_ID = z.string().describe('The storeId from the SAME listing row — it lets the email resolve in any mailbox, not just the default one').optional();

/** The start of an email's text for its row, and whether there is more of it. Neither, when no text was asked for. */
export function bodyPreview(text: string, maxChars: number) {
    return maxChars > 0 ? {bodyPreview: text.slice(0, maxChars), bodyTruncated: text.length > maxChars} : {};
}

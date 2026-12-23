// What every tool module registers through.
import type { CallToolResult, McpServer, RegisteredTool, ServerContext } from '@modelcontextprotocol/server';
import type { OutlookBridge } from '@dawnlit/outlook-bridge';

/** Every tool this package can register. */
export const OUTLOOK_TOOL_NAMES = [
    'get_outlook_accounts',
    'list_outlook_inbox',
    'read_outlook_email_body',
    'search_outlook_inbox',
    'read_selected_outlook_email',
    'list_outlook_inbox_folders',
    'move_outlook_emails',
    'reply_outlook_email',
    'send_outlook_email',
    'list_outlook_signatures',
    'outlook_templates',
    'save_outlook_attachment',
    'read_outlook_attachment',
    'outlook_drafts',
    'send_all_drafts',
    'delete_outlook_emails',
    'outlook_bounces',
] as const;

export type OutlookToolName = typeof OUTLOOK_TOOL_NAMES[number];

export interface OutlookToolsOptions {
    /**
     * The bridge the tools call. Defaults to Outlook on this machine, under the
     * process-wide settings; pass `createOutlookBridge({ timeoutMs, tempDir, … })`
     * to give the tools their own, `createGmailBridge(…)` for Gmail mailboxes, or
     * any object implementing `OutlookBridge` — a fake in tests, say. A call its
     * client cancels is stopped through the bridge's `withOptions`: one without
     * it carries on to the end.
     */
    bridge?: OutlookBridge;
    /**
     * Register only what leaves the mailbox unchanged: the reading tools, plus
     * the read actions of `outlook_templates`, `outlook_drafts` and
     * `outlook_bounces`. Nothing that sends, files, saves into or deletes from
     * the mailbox is registered.
     */
    readOnly?: boolean;
    /** Tools to leave out, by name. An unknown name throws, so a typo can't silently register a tool. */
    exclude?: readonly OutlookToolName[];
}

/** The tools registered, by name — each one the SDK's handle for enabling, disabling or removing it. */
export type RegisteredOutlookTools = Partial<Record<OutlookToolName, RegisteredTool>>;

/** Whether a tool can change the mailbox or send mail. */
type ToolAccess = 'read' | 'write';

/**
 * What the tools need of an `McpServer`. Asking for the whole class would refuse the
 * server of every TypeScript project built as ES modules: the SDK declares it once for
 * those and once for CommonJS, and private members keep the two from matching.
 */
export type ToolServer = Pick<McpServer, 'registerTool'>;

export interface ToolContext {
    readonly server: ToolServer;
    readonly readOnly: boolean;

    /** Register a tool unless it is excluded, or writes while `readOnly` is set. */
    add(name: OutlookToolName, access: ToolAccess, register: () => RegisteredTool): void;

    /**
     * A tool's handler, from what the tool does with a call. `run` gets the bridge
     * for that one call, which stops when the client cancels it: there is no other
     * here, so no tool can go on sending or moving mail after its client gave up.
     * A failure comes back as an error result.
     */
    handler<Args>(run: (args: Args, bridge: OutlookBridge) => Promise<CallToolResult>): (args: Args, call: ServerContext) => Promise<CallToolResult>;
}

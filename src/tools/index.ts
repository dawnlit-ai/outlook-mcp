// Generic Outlook MCP tools: what @dawnlit/outlook-bridge can do, as tools any
// MCP server can register. Nothing here knows any application's domain — no
// email templates beyond what a mailbox itself stores, no rules about what
// counts as a given kind of email. A host layers those on by registering its
// own tools beside these.
import { createOutlookBridge, type OutlookBridge, type OutlookBridgeInstance } from '@dawnlit/outlook-bridge';
import type { McpServer } from '@modelcontextprotocol/server';
import { toolHandler } from '../results';
import { registerAttachmentTools } from './attachments';
import { registerBounceTools } from './bounces';
import { registerCleanupTools } from './cleanup';
import { registerComposeTools } from './compose';
import { registerDraftTools } from './drafts';
import { registerInboxTools } from './inbox';
import {
    OUTLOOK_TOOL_NAMES,
    type OutlookToolName,
    type OutlookToolsOptions,
    type RegisteredOutlookTools,
    type ToolContext,
} from './context';

/**
 * `bridge` for one call, stopped by `signal` as well as by any signal of its own.
 * A bridge without settings to change, such as a fake, is used as it is.
 */
function stoppedBy(signal: AbortSignal, bridge: OutlookBridge): OutlookBridge {
    const instance = bridge as OutlookBridge & Partial<Pick<OutlookBridgeInstance, 'options' | 'withOptions'>>;
    if (!instance.withOptions) return bridge;
    const own = instance.options?.signal;
    return instance.withOptions({signal: own ? AbortSignal.any([own, signal]) : signal});
}

/**
 * Register the Outlook tools on `server` — every one by default; see
 * `OutlookToolsOptions` to register a read-only set, leave tools out, or point
 * them at a configured bridge. Returns the registered tools by name.
 */
export function registerOutlookTools(server: McpServer, options: OutlookToolsOptions = {}): RegisteredOutlookTools {
    const exclude = new Set<string>(options.exclude ?? []);
    const unknown = [...exclude].filter(name => !(OUTLOOK_TOOL_NAMES as readonly string[]).includes(name));
    if (unknown.length > 0) {
        throw new TypeError(`Unknown Outlook tool(s) to exclude: ${unknown.join(', ')}. Known tools: ${OUTLOOK_TOOL_NAMES.join(', ')}.`);
    }

    const registered: RegisteredOutlookTools = {};
    const context: ToolContext = {
        server,
        readOnly: options.readOnly ?? false,
        add(name: OutlookToolName, access, register) {
            if (exclude.has(name) || (access === 'write' && context.readOnly)) return;
            registered[name] = register();
        },
        handler: run => toolHandler((args, call) =>
            // Made at each call, so that it runs under the process-wide settings as they then are.
            run(args, stoppedBy(call.mcpReq.signal, options.bridge ?? createOutlookBridge()))),
    };

    registerInboxTools(context);
    registerComposeTools(context);
    registerAttachmentTools(context);
    registerDraftTools(context);
    registerCleanupTools(context);
    registerBounceTools(context);
    return registered;
}

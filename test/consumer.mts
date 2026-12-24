// The README's examples, as a TypeScript project built as ES modules has them. Never
// run: `npm test` checks that they compile.
import {
    createGmailBridge,
    createOutlookBridge,
    type GmailSignInStore,
    type GoogleClient
} from '@dawnlit/outlook-bridge';
import { registerOutlookTools } from '@dawnlit/outlook-mcp';
import { McpServer, type RegisteredTool } from '@modelcontextprotocol/server';
import { StdioServerTransport } from '@modelcontextprotocol/server/stdio';

const server = new McpServer({name: 'my-server', version: '1.0.0'});

registerOutlookTools(server);

const tools = registerOutlookTools(server, {
    readOnly: true,
    exclude: ['read_outlook_attachment'],
    bridge: createOutlookBridge({timeoutMs: 120_000}),
});
const listInbox: RegisteredTool | undefined = tools.list_outlook_inbox;
listInbox?.disable();

declare const client: GoogleClient;
declare const store: GmailSignInStore;
declare const openInBrowser: (url: string) => void;

const gmail = createGmailBridge({appName: 'My app', client: () => client, store, open: openInBrowser});
await gmail.signIn();
registerOutlookTools(server, {bridge: gmail});

await server.connect(new StdioServerTransport());

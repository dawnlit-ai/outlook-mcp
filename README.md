# @dawnlit/outlook-mcp

[MCP](https://modelcontextprotocol.io) tools that let an AI model read, write and file email. One call adds them to your
own MCP server.

They work wherever [`@dawnlit/outlook-bridge`](https://github.com/dawnlit-ai/outlook-bridge) does: Outlook on Windows,
*legacy* Outlook on a Mac, and Gmail on any computer.

## Install

```bash
npm install @dawnlit/outlook-mcp @modelcontextprotocol/server zod
```

## Use

```ts
import { McpServer } from '@modelcontextprotocol/server';
import { StdioServerTransport } from '@modelcontextprotocol/server/stdio';
import { registerOutlookTools } from '@dawnlit/outlook-mcp';

const server = new McpServer({ name: 'my-server', version: '1.0.0' });

registerOutlookTools(server);
// ...register your own tools alongside...

await server.connect(new StdioServerTransport());
```

### Options

```ts
import { createOutlookBridge } from '@dawnlit/outlook-bridge';

const tools = registerOutlookTools(server, {
    readOnly: true,                                      // only what leaves the mailbox unchanged
    exclude: ['read_outlook_attachment'],                // tools to leave out
    bridge: createOutlookBridge({ timeoutMs: 120_000 }), // a bridge with settings of its own
});

tools.list_outlook_inbox?.disable(); // each tool can be turned off later
```

To import the bridge yourself, as here, install it too: `npm install @dawnlit/outlook-bridge@^3.0`.

### Gmail

Pass in a Gmail bridge. Signing in is up to your app, as no tool does it. The bridge's
[Gmail page](https://github.com/dawnlit-ai/outlook-bridge/blob/main/docs/gmail.md) says what it needs.

```ts
import { createGmailBridge } from '@dawnlit/outlook-bridge';

const gmail = createGmailBridge({ appName: 'My app', client: () => client, store, open: openInBrowser });
await gmail.signIn(); // once for each mailbox
registerOutlookTools(server, { bridge: gmail });
```

## Tools

| Tool                          | What it does                                                       | With `readOnly`  |
|-------------------------------|--------------------------------------------------------------------|------------------|
| `get_outlook_accounts`        | Lists the mailboxes                                                | yes              |
| `list_outlook_inbox_folders`  | Lists the folders                                                  | yes              |
| `list_outlook_inbox`          | Lists recent email in the Inbox or another folder                  | yes              |
| `search_outlook_inbox`        | Searches the Inbox and the folders in it                           | yes              |
| `read_outlook_email_body`     | Reads one email                                                    | yes              |
| `read_selected_outlook_email` | Reads the email selected in Outlook (not on Gmail)                 | yes              |
| `save_outlook_attachment`     | Saves an attachment to a temporary folder                          | yes              |
| `read_outlook_attachment`     | Reads an attachment: a PDF, an .xlsx, a text file or an image      | yes              |
| `list_outlook_signatures`     | Lists the signatures                                               | yes              |
| `outlook_templates`           | Template emails: `list`, `save`                                    | `list`           |
| `outlook_drafts`              | Drafts: `list`, `send`, `delete`                                   | `list`           |
| `outlook_bounces`             | Bounced mail: `list`, `report` who didn't get what, `clean` it out | `list`, `report` |
| `reply_outlook_email`         | Replies, as a draft or sent                                        | no               |
| `send_outlook_email`          | Writes a new email, as a draft or sent                             | no               |
| `send_all_drafts`             | Sends every draft in a mailbox                                     | no               |
| `move_outlook_emails`         | Moves emails to a folder                                           | no               |
| `delete_outlook_emails`       | Moves emails to Deleted Items                                      | no               |

- **Safety.** The descriptions tell the model to preview before it sends, try a delete before doing it, and ask before a
  bulk action. Each tool also carries the MCP annotations a host uses to decide what to confirm.
- **Errors.** A failed call has `isError: true`, and its text starts with one of the bridge's
  [error codes](https://github.com/dawnlit-ai/outlook-bridge#errors), such as `[NOT_FOUND]`. `[PERMISSION_DENIED]` means
  a person has to act: on a Mac, give the app it names Full Disk Access; on Gmail, sign in again. An attachment that can't
  be read, such as a PDF with a password, says why, without a code.
- **Cancelling.** A call its client cancels stops, but what it had already done stays done. Look at what is left before
  repeating a batch.

## Reading files

The code behind `read_outlook_attachment` can be used on its own:

- `extractAttachmentContent(path)` gives the text of a PDF, an .xlsx or a text file, or the bytes of an image.
- `readPdfText(path)` and `readXlsxText(path)` read just those. A workbook too large to read whole is cut short, with a
  line that says so.
- `@dawnlit/outlook-mcp/pdf` has `readPdfText` alone, and loads nothing else.

## Development

```bash
npm test
```

This builds the package, checks that the examples above compile, and tests the tools without Outlook. Keep the tools
general: a rule that belongs to one application, such as what counts as an invoice, goes in a tool of that application's
own.

## License

Apache-2.0 © Dawnlit

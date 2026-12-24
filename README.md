# @dawnlit/outlook-mcp

[MCP](https://modelcontextprotocol.io) tools for [`@dawnlit/outlook-bridge`](https://github.com/dawnlit-ai/outlook-bridge):
register Outlook reading, searching, replying, drafting, template, attachment and cleanup tools on any MCP server with
one call. Every tool is a thin, generic wrapper over the bridge — no application's business rules — so it serves a
logistics assistant, a sales CRM or a personal agent equally.

Works wherever the bridge does: Outlook on Windows, legacy Outlook for Mac, and [Gmail](#gmail) on any platform.

## Install

```bash
npm install @dawnlit/outlook-mcp @modelcontextprotocol/server zod
```

`@dawnlit/outlook-bridge` comes along as a dependency. `@modelcontextprotocol/server` (v2) and `zod` (v4) are peer
dependencies, so the tools register on the same SDK your server already uses.

If your own code imports the bridge — to pass a configured `bridge`, as under [Options](#options) — install it
yourself, at a version this package accepts:

```bash
npm install @dawnlit/outlook-bridge@^3.0
```

npm's hoisting would find it anyway, but pnpm and Yarn Plug'n'Play refuse to import a package you haven't declared.

## Usage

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
    // Only tools that leave the mailbox unchanged.
    readOnly: true,
    // Leave specific tools out (an unknown name throws).
    exclude: ['read_outlook_attachment'],
    // Give the tools a timeout or cancellation of their own — or a fake in tests.
    bridge: createOutlookBridge({ timeoutMs: 120_000 }),
});

tools.list_outlook_inbox?.disable(); // each registered tool is the SDK's handle
```

### Gmail

The tools work on Gmail mailboxes too, with no Outlook installed. Give them the bridge's Gmail side
([what it takes](https://github.com/dawnlit-ai/outlook-bridge#gmail)). Signing in is your app's to do, as no tool does:

```ts
import { createGmailBridge } from '@dawnlit/outlook-bridge';

const gmail = createGmailBridge({ appName: 'My app', client: () => client, store, open: openInBrowser });
await gmail.signIn(); // once for each mailbox: `store` keeps it
registerOutlookTools(server, { bridge: gmail });
```

They keep their names, and labels appear as folders. One needs Outlook itself, and fails on Gmail with
`[NOT_IMPLEMENTED]`: `read_selected_outlook_email`, which you can leave out with `exclude`. It is registered all the
same, since a bridge can switch between the two while the server runs; its description tells the model.

### Cancelled calls

When a client cancels a call, or gives up waiting for one and says so, the call stops: nothing more is read, sent or
moved. What it had already done stays done, so before repeating a cancelled batch, look at what is left — with
`outlook_drafts`, say. A `signal` you gave the bridge yourself goes on working beside it. This goes through the bridge's
`withOptions`, so a fake of your own needs one as well, which can give back the fake itself.

## Tools

| Tool                          | Access       | What it does                                                                                                         |
|-------------------------------|--------------|----------------------------------------------------------------------------------------------------------------------|
| `get_outlook_accounts`        | read         | The mailboxes the tools can reach.                                                                                   |
| `list_outlook_inbox`          | read         | Recent mail from the Inbox root or one folder (including Sent Items, Drafts, …), with previews and attachment names. |
| `search_outlook_inbox`        | read         | The Inbox and every folder under it, by subject glob, date window, attachments and folder.                           |
| `read_outlook_email_body`     | read         | One email's plain-text body, split from the quoted thread.                                                           |
| `read_selected_outlook_email` | read         | The email selected or open in Outlook (not Gmail), with its ids, its folder, and its body less the quoted thread.    |
| `list_outlook_inbox_folders`  | read         | The folders under the Inbox, or every folder in the mailbox, with item counts.                                       |
| `list_outlook_signatures`     | read         | The names of the signatures set up, and which to use.                                                                |
| `outlook_templates`           | read / write | Template emails in a mailbox folder: `list`, and `save` a new one.                                                   |
| `save_outlook_attachment`     | read         | Save one attachment to a private temp directory; returns its path.                                                   |
| `read_outlook_attachment`     | read         | An attachment's text (PDF, .xlsx, text files) or its image, inline.                                                  |
| `outlook_drafts`              | read / write | The account's drafts: `list`, and `delete` or `send` chosen ones.                                                    |
| `outlook_bounces`             | read / write | Bounce-backs: `list` them, `report` which sent messages bounced and for whom, `clean` them out.                      |
| `move_outlook_emails`         | write        | File emails into a folder, by name or full path — including Deleted Items, recoverably; returns their new ids.       |
| `reply_outlook_email`         | write        | A threaded reply, from HTML or a template (section, placeholders, signature); a silent draft reports its id.         |
| `send_outlook_email`          | write        | A new email: to/cc/bcc, attachments, a signature, sent or staged as a draft (a silent draft reports its id).         |
| `send_all_drafts`             | write        | Send every draft of an account.                                                                                      |
| `delete_outlook_emails`       | write        | Delete mail by id, into Deleted Items (dry-run first).                                                               |

With `readOnly`, the write tools aren't registered, `outlook_templates` and `outlook_drafts` offer only `list`, and
`outlook_bounces` only `list` and `report`.

Every tool declares MCP annotations (`readOnlyHint`, `destructiveHint`, `idempotentHint`, `openWorldHint`) so a host can
decide what needs confirmation, and a title for display. The descriptions tell the model the safety rules that matter —
preview before sending, dry-run before deleting, confirm before bulk actions.

### Errors

A failed call returns a tool result with `isError: true`, its text led by the bridge's error code —
`[ACCOUNT_NOT_FOUND] …`, `[NOT_FOUND] Folder 'Invoices' not found. …`, `[INVALID_REQUEST] …` — so a model can act on the
kind of failure rather than parse its wording.

On a Mac, `[PERMISSION_DENIED] …` means macOS kept the bridge from Outlook's profile, the only place a Microsoft 365
mailbox synced through Microsoft's cloud is listed. The message names the app to give **Full Disk Access** — the one
running your server, or the terminal or editor it was started from.

On Gmail, `[PERMISSION_DENIED] …` means Google refused, most often because a sign-in has ended and has to be made again.
`[API_FAILED] …` is any other refusal, or Google out of reach.

## Also exported

- `extractAttachmentContent(path)` — the file reading behind `read_outlook_attachment`: text from PDF, .xlsx and text
  formats, or an image's bytes for an image block. It resolves to an `ExtractedAttachment` — an `ExtractedText` or an
  `ExtractedImage`, all three exported as types — and an image over `MAX_IMAGE_BYTES` comes back as a note, not bytes.
- `readPdfText(path)`, `readXlsxText(path)` — the two extractors on their own. `readPdfText` is also available as
  `@dawnlit/outlook-mcp/pdf`, which loads nothing else. `readXlsxText` gives each cell as the sheet shows it, `51%`
  rather than `0.51`, and dates as `YYYY-MM-DD`. It is safe on a file from a stranger: a workbook too large to read in
  full, whatever its size on disk, ends with a line that says so.
- `OUTLOOK_TOOL_NAMES` and the `OutlookToolName`, `OutlookToolsOptions` and `RegisteredOutlookTools` types.

## What's deliberately not here

Anything encoding one application's conventions rather than Outlook's own — what counts as a particular kind of email,
an app's own stored templates, rules for when to block a sender. Build those as your own tools beside these, calling
`@dawnlit/outlook-bridge` directly for anything this package doesn't cover.

## Development

```bash
npm run build   # tsc → dist/
npm test        # build, check that the examples above compile, then node:test — no Outlook needed
```

The tests register the tools against a recording server with a fake bridge (what each tool declares and hands the
bridge), and against a real `McpServer` over the SDK's in-memory transport (what a client actually receives).

## License

Apache-2.0 © Dawnlit

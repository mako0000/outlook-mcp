import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { z } from 'zod';
import { OutlookBridge, toWindowsPath } from './bridge.js';

const readEmailsSchema = z.object({
  limit: z.number().int().min(1).max(50).default(10).describe('Maximum number of emails to return (1-50).'),
  folder: z.enum(['inbox', 'sent', 'drafts', 'deleted', 'outbox']).default('inbox').describe('Outlook folder to read from.'),
  unread_only: z.boolean().default(false).describe('Return only unread emails.'),
  since_hours: z.number().int().min(1).optional().describe('Only return emails received within the last N hours.'),
  search: z.string().optional().describe('Case-insensitive substring to match against subject or body.'),
  include_body: z.boolean().default(false).describe('Include the full plain-text body (may trigger Outlook security prompts).'),
});

const createEmailSchema = z.object({
  to: z.array(z.string().min(1)).min(1).describe('Primary recipients. One address per item.'),
  subject: z.string().min(1).describe('Subject line of the email.'),
  body: z.string().default('').describe('Email body. Plain text by default, HTML when is_html is true.'),
  cc: z.array(z.string().min(1)).optional().describe('Optional Cc recipients.'),
  bcc: z.array(z.string().min(1)).optional().describe('Optional Bcc recipients.'),
  is_html: z.boolean().default(false).describe('Treat body as HTML instead of plain text.'),
  importance: z.enum(['low', 'normal', 'high']).default('normal').describe('Message importance flag.'),
  attachments: z
    .array(z.string().min(1))
    .optional()
    .describe('Optional file paths to attach. WSL paths are converted to Windows paths automatically.'),
  send: z
    .boolean()
    .default(false)
    .describe('When false (default) the message is saved to the Drafts folder for review. When true it is sent immediately.'),
});

function splitAddresses(values?: string[]): string[] {
  if (!values) return [];
  const result: string[] = [];
  for (const value of values) {
    for (const part of value.split(/[;,]/)) {
      const trimmed = part.trim();
      if (trimmed && !result.includes(trimmed)) {
        result.push(trimmed);
      }
    }
  }
  return result;
}

function errorResult(message: string) {
  return { content: [{ type: 'text' as const, text: message }], isError: true };
}

export async function createServer(): Promise<{ server: McpServer; bridge: OutlookBridge }> {
  const bridge = new OutlookBridge();
  await bridge.start();

  const server = new McpServer(
    { name: 'outlook-mcp', version: '0.2.0' },
    { capabilities: { tools: {} }, instructions: 'Local Outlook MCP server using the Windows COM bridge.' }
  );

  server.registerTool(
    'read_emails',
    {
      title: 'Read Outlook emails',
      description:
        'Read emails from the local Outlook mailbox via the Windows COM bridge. ' +
        'Supports filtering by folder, unread status, recency and search term.',
      inputSchema: readEmailsSchema,
    },
    async (args) => {
      try {
        const response = await bridge.readEmails({
          limit: args.limit,
          folder: args.folder,
          unread_only: args.unread_only,
          since_hours: args.since_hours,
          search: args.search,
          include_body: args.include_body,
        });

        if (!response.success) {
          return errorResult(`Error reading emails: ${response.error}`);
        }

        const messages = response.messages;
        if (messages.length === 0) {
          return { content: [{ type: 'text', text: 'No emails found matching the criteria.' }] };
        }

        const text = JSON.stringify(messages, null, 2);
        return { content: [{ type: 'text', text }] };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return errorResult(`Outlook bridge error: ${message}`);
      }
    }
  );

  server.registerTool(
    'create_email',
    {
      title: 'Create an Outlook email',
      description:
        'Create a new email in the local Outlook mailbox via the Windows COM bridge. ' +
        'Supports To/Cc/Bcc, plain-text or HTML body, importance and file attachments. ' +
        'By default the message is saved as a draft (send=false); set send=true to deliver it.',
      inputSchema: createEmailSchema,
    },
    async (args) => {
      const to = splitAddresses(args.to);
      if (to.length === 0) {
        return errorResult('At least one recipient is required in "to".');
      }

      try {
        const response = await bridge.createEmail({
          to,
          cc: splitAddresses(args.cc),
          bcc: splitAddresses(args.bcc),
          subject: args.subject,
          body: args.body,
          is_html: args.is_html,
          importance: args.importance,
          send: args.send,
          attachments: (args.attachments ?? []).map(toWindowsPath),
        });

        if (!response.success) {
          return errorResult(`Error creating email: ${response.error}`);
        }

        const email = response.email;
        const summary = [
          `${email.status === 'sent' ? 'Sent' : 'Saved as draft'}: "${email.subject}"`,
          `To: ${email.to}`,
          email.cc ? `Cc: ${email.cc}` : null,
          email.bcc ? `Bcc: ${email.bcc}` : null,
          email.attachments ? `Attachments: ${email.attachments}` : null,
          email.status === 'draft' ? `Folder: ${email.folderPath}` : null,
          email.entryId ? `EntryID: ${email.entryId}` : null,
        ]
          .filter(Boolean)
          .join('\n');

        return { content: [{ type: 'text', text: summary }] };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return errorResult(`Outlook bridge error: ${message}`);
      }
    }
  );

  return { server, bridge };
}

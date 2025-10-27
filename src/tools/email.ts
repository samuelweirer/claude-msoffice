import { Client } from "@microsoft/microsoft-graph-client";
import { Tool } from "@modelcontextprotocol/sdk/types.js";

export const emailTools: Tool[] = [
  {
    name: "outlook_email_list",
    description: "List recent emails from Outlook inbox. Returns subject, sender, date, and preview.",
    inputSchema: {
      type: "object",
      properties: {
        count: {
          type: "number",
          description: "Number of emails to retrieve (default: 10, max: 50)",
          default: 10,
        },
        folder: {
          type: "string",
          description: "Mail folder to list from (inbox, sent, drafts, etc.). Default: inbox",
          default: "inbox",
        },
      },
    },
  },
  {
    name: "outlook_email_read",
    description: "Read the full content of a specific email by ID",
    inputSchema: {
      type: "object",
      properties: {
        messageId: {
          type: "string",
          description: "The ID of the email message to read",
        },
      },
      required: ["messageId"],
    },
  },
  {
    name: "outlook_email_send",
    description: "Send a new email from Outlook",
    inputSchema: {
      type: "object",
      properties: {
        to: {
          type: "array",
          items: { type: "string" },
          description: "Array of recipient email addresses",
        },
        subject: {
          type: "string",
          description: "Email subject",
        },
        body: {
          type: "string",
          description: "Email body content (HTML or plain text)",
        },
        cc: {
          type: "array",
          items: { type: "string" },
          description: "Array of CC email addresses (optional)",
        },
        isHtml: {
          type: "boolean",
          description: "Whether the body is HTML (default: false)",
          default: false,
        },
      },
      required: ["to", "subject", "body"],
    },
  },
  {
    name: "outlook_email_search",
    description: "Search emails in Outlook using a query string",
    inputSchema: {
      type: "object",
      properties: {
        query: {
          type: "string",
          description: "Search query (searches in subject, body, and sender)",
        },
        count: {
          type: "number",
          description: "Number of results to return (default: 10, max: 50)",
          default: 10,
        },
      },
      required: ["query"],
    },
  },
];

export async function handleEmailTool(
  client: Client,
  toolName: string,
  args: any
) {
  switch (toolName) {
    case "outlook_email_list": {
      const count = Math.min(args.count || 10, 50);
      const folder = args.folder || "inbox";

      const messages = await client
        .api(`/me/mailFolders/${folder}/messages`)
        .top(count)
        .select("id,subject,from,receivedDateTime,bodyPreview,isRead")
        .orderby("receivedDateTime DESC")
        .get();

      const formatted = messages.value.map((msg: any) => ({
        id: msg.id,
        subject: msg.subject,
        from: msg.from?.emailAddress?.address,
        fromName: msg.from?.emailAddress?.name,
        date: msg.receivedDateTime,
        preview: msg.bodyPreview,
        isRead: msg.isRead,
      }));

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(formatted, null, 2),
          },
        ],
      };
    }

    case "outlook_email_read": {
      const messageId = args.messageId;
      const message = await client
        .api(`/me/messages/${messageId}`)
        .select("id,subject,from,receivedDateTime,body,toRecipients,ccRecipients")
        .get();

      const formatted = {
        id: message.id,
        subject: message.subject,
        from: {
          email: message.from?.emailAddress?.address,
          name: message.from?.emailAddress?.name,
        },
        date: message.receivedDateTime,
        to: message.toRecipients?.map((r: any) => ({
          email: r.emailAddress?.address,
          name: r.emailAddress?.name,
        })),
        cc: message.ccRecipients?.map((r: any) => ({
          email: r.emailAddress?.address,
          name: r.emailAddress?.name,
        })),
        body: message.body?.content,
        bodyType: message.body?.contentType,
      };

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(formatted, null, 2),
          },
        ],
      };
    }

    case "outlook_email_send": {
      const message = {
        subject: args.subject,
        body: {
          contentType: args.isHtml ? "HTML" : "Text",
          content: args.body,
        },
        toRecipients: args.to.map((email: string) => ({
          emailAddress: { address: email },
        })),
        ccRecipients: args.cc?.map((email: string) => ({
          emailAddress: { address: email },
        })),
      };

      await client.api("/me/sendMail").post({ message });

      return {
        content: [
          {
            type: "text",
            text: `Email sent successfully to ${args.to.join(", ")}`,
          },
        ],
      };
    }

    case "outlook_email_search": {
      const count = Math.min(args.count || 10, 50);
      const messages = await client
        .api("/me/messages")
        .search(`"${args.query}"`)
        .top(count)
        .select("id,subject,from,receivedDateTime,bodyPreview")
        .get();

      const formatted = messages.value.map((msg: any) => ({
        id: msg.id,
        subject: msg.subject,
        from: msg.from?.emailAddress?.address,
        fromName: msg.from?.emailAddress?.name,
        date: msg.receivedDateTime,
        preview: msg.bodyPreview,
      }));

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(formatted, null, 2),
          },
        ],
      };
    }

    default:
      throw new Error(`Unknown email tool: ${toolName}`);
  }
}

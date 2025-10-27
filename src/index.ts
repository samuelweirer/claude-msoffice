#!/usr/bin/env node

import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "./graph-client.js";
import { emailTools, handleEmailTool } from "./tools/email.js";
import { calendarTools, handleCalendarTool } from "./tools/calendar.js";
import { todoTools, handleTodoTool } from "./tools/todo.js";

const server = new Server(
  {
    name: "microsoft365-mcp-server",
    version: "1.0.0",
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

// List all available tools
server.setRequestHandler(ListToolsRequestSchema, async () => {
  return {
    tools: [...emailTools, ...calendarTools, ...todoTools],
  };
});

// Handle tool execution
server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;

  try {
    const client = await getGraphClient();

    // Route to appropriate handler
    if (name.startsWith("outlook_email_")) {
      return await handleEmailTool(client, name, args);
    } else if (name.startsWith("outlook_calendar_")) {
      return await handleCalendarTool(client, name, args);
    } else if (name.startsWith("todo_")) {
      return await handleTodoTool(client, name, args);
    }

    throw new Error(`Unknown tool: ${name}`);
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    return {
      content: [
        {
          type: "text",
          text: `Error: ${errorMessage}`,
        },
      ],
    };
  }
});

// Start the server
async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("Microsoft 365 MCP Server running on stdio");
}

main().catch((error) => {
  console.error("Fatal error:", error);
  process.exit(1);
});

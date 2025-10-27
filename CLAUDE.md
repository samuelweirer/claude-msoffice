# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a Model Context Protocol (MCP) server that provides integration between Claude Code and Microsoft 365 services (Outlook Email, Outlook Calendar, and Microsoft To Do). It uses the Microsoft Graph API to interact with these services.

## Development Commands

### Build the project
```bash
npm run build
```
Compiles TypeScript source files from `src/` to JavaScript in `dist/`

### Watch mode (auto-rebuild on changes)
```bash
npm run watch
```

### Development mode (run without building)
```bash
npm run dev
```

### Install dependencies
```bash
npm install
```

## Architecture

### High-Level Structure

The MCP server is built using TypeScript and the `@modelcontextprotocol/sdk` package. It communicates with Claude Code over stdio and uses the Microsoft Graph API to interact with Microsoft 365 services.

```
┌─────────────┐         stdio         ┌──────────────────┐
│ Claude Code │ ◄────────────────────► │   MCP Server     │
└─────────────┘                        │  (this project)  │
                                       └──────────────────┘
                                                │
                                                │ HTTPS
                                                ▼
                                       ┌──────────────────┐
                                       │ Microsoft Graph  │
                                       │      API         │
                                       └──────────────────┘
                                                │
                                                ▼
                                       ┌──────────────────┐
                                       │  Microsoft 365   │
                                       │ (Outlook, To Do) │
                                       └──────────────────┘
```

### Code Organization

- **`src/index.ts`**: Main MCP server entry point
  - Sets up the MCP server with stdio transport
  - Registers tool handlers
  - Routes tool calls to appropriate handlers

- **`src/graph-client.ts`**: Microsoft Graph API client setup
  - Handles authentication (Client Credentials or Device Code Flow)
  - Creates and caches the authenticated Graph client
  - Loads credentials from `.env` file

- **`src/tools/`**: Tool implementations organized by service
  - **`email.ts`**: Outlook email operations (list, read, send, search)
  - **`calendar.ts`**: Calendar operations (list, create, update, delete events)
  - **`todo.ts`**: Microsoft To Do operations (lists, tasks, CRUD operations)

Each tool module exports:
1. An array of tool definitions (name, description, input schema)
2. A handler function that processes tool calls for that service

### Authentication Flow

The server supports two authentication methods via Azure AD:

1. **Client Credentials Flow** (default):
   - Uses `CLIENT_ID`, `CLIENT_SECRET`, and `TENANT_ID`
   - Best for automated scenarios
   - Requires app registration with client secret

2. **Device Code Flow** (when `USE_DEVICE_CODE_FLOW=true`):
   - Interactive browser authentication
   - Simpler for personal use
   - No client secret needed

Authentication is handled by `@azure/identity` package with credentials passed to the Microsoft Graph client.

### Tool Naming Convention

All tools follow a consistent naming pattern:
- Email tools: `outlook_email_<action>`
- Calendar tools: `outlook_calendar_<action>`
- To Do tools: `todo_<action>`

### Key Dependencies

- **`@modelcontextprotocol/sdk`**: MCP protocol implementation
- **`@microsoft/microsoft-graph-client`**: Microsoft Graph API client
- **`@azure/identity`**: Azure AD authentication
- **`dotenv`**: Environment variable management

### Configuration

Configuration is loaded from `.env` file:
- `TENANT_ID`: Azure AD tenant ID
- `CLIENT_ID`: Azure AD application ID
- `CLIENT_SECRET`: Azure AD client secret (if using Client Credentials Flow)
- `USE_DEVICE_CODE_FLOW`: Set to 'true' to use Device Code Flow instead

### Error Handling

- All tool handlers are wrapped in try-catch blocks in `src/index.ts`
- Errors are returned as MCP error responses with descriptive messages
- Graph API errors are propagated with their original error messages

### MCP Server Registration

To use this server with Claude Code, it must be registered in the Claude Code config file (location varies by OS):
- Windows: `%APPDATA%\Claude\claude_desktop_config.json`
- macOS: `~/Library/Application Support/Claude/claude_desktop_config.json`
- Linux: `~/.config/claude/claude_desktop_config.json`

The server runs as a subprocess spawned by Claude Code and communicates via stdio.

## Common Development Workflows

### Adding a New Tool

1. Choose the appropriate file in `src/tools/` (or create a new one)
2. Add tool definition to the tools array with name, description, and input schema
3. Implement the handler logic in the handler function
4. Update the routing logic in `src/index.ts` if adding a new tool category
5. Rebuild with `npm run build`
6. Restart Claude Code to load the new tool

### Modifying Authentication

Authentication setup is in `src/graph-client.ts`. The client is initialized lazily on first tool call and cached for subsequent calls. To change auth flow, modify the credential creation logic in `getGraphClient()`.

### Testing Changes

After making changes:
1. Run `npm run build` to compile TypeScript
2. Restart Claude Code to reload the MCP server
3. Test the tools by asking Claude to use them in conversation

### Debugging

- Server logs go to stderr (visible in Claude Code's MCP server logs)
- Use `console.error()` for debug logging (don't use `console.log()` as stdout is used for MCP protocol)
- Check Azure Portal for API permission issues
- Verify `.env` file has correct credentials

## Microsoft Graph API Permissions Required

The Azure AD app registration needs these delegated permissions:
- `Mail.ReadWrite`: Read and write mail
- `Mail.Send`: Send mail
- `Calendars.ReadWrite`: Read and write calendars
- `Tasks.ReadWrite`: Read and write tasks
- `offline_access`: Maintain access
- `User.Read`: Read user profile

Admin consent must be granted for these permissions.

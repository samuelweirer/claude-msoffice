# Microsoft 365 MCP Server

A Model Context Protocol (MCP) server that integrates Claude Code with Microsoft 365 services, including Outlook Email, Outlook Calendar, and Microsoft To Do.

## Features

### 📧 Outlook Email
- List recent emails from inbox or other folders
- Read full email content
- Send new emails
- Search emails by query

### 📅 Outlook Calendar
- List upcoming calendar events
- Get detailed event information
- Create new calendar events (including Teams meetings)
- Update existing events
- Delete events

### ✅ Microsoft To Do
- List all task lists
- List tasks in specific lists
- Create new tasks with due dates and reminders
- Update task status and details
- Mark tasks as completed
- Delete tasks
- Create new task lists

## Quick Start

1. **Install dependencies**:
   ```bash
   npm install
   ```

2. **Set up Azure AD authentication** (see [SETUP.md](SETUP.md) for detailed instructions):
   - Register an app in Azure Portal
   - Copy your `TENANT_ID`, `CLIENT_ID`, and `CLIENT_SECRET`
   - Create a `.env` file with your credentials

3. **Build the project**:
   ```bash
   npm run build
   ```

4. **Configure Claude Code** by adding to your config file:
   ```json
   {
     "mcpServers": {
       "microsoft365": {
         "command": "node",
         "args": ["/absolute/path/to/office-claude/dist/index.js"]
       }
     }
   }
   ```

5. **Restart Claude Code** and start using the tools!

## Available Tools

### Email Tools

- **outlook_email_list**: List recent emails
- **outlook_email_read**: Read a specific email
- **outlook_email_send**: Send a new email
- **outlook_email_search**: Search emails

### Calendar Tools

- **outlook_calendar_list_events**: List upcoming events
- **outlook_calendar_get_event**: Get event details
- **outlook_calendar_create_event**: Create a new event
- **outlook_calendar_update_event**: Update an event
- **outlook_calendar_delete_event**: Delete an event

### To Do Tools

- **todo_list_lists**: List all task lists
- **todo_list_tasks**: List tasks in a list
- **todo_create_task**: Create a new task
- **todo_update_task**: Update a task
- **todo_complete_task**: Mark a task as completed
- **todo_delete_task**: Delete a task
- **todo_create_list**: Create a new task list

## Usage Examples

### Example: List Recent Emails

```
You: Show me my 5 most recent emails
Claude: [Uses outlook_email_list tool with count=5]
```

### Example: Create a Calendar Event

```
You: Schedule a team meeting tomorrow at 2 PM for 1 hour with alice@example.com and bob@example.com. Make it a Teams meeting.
Claude: [Uses outlook_calendar_create_event tool with appropriate parameters]
```

### Example: Create a Task

```
You: Add a task to my To Do list: "Review project proposal" due next Friday with high importance
Claude: [Uses todo_list_lists to find your lists, then todo_create_task to create the task]
```

### Example: Send an Email

```
You: Send an email to john@example.com with subject "Project Update" and let him know the project is on track
Claude: [Uses outlook_email_send tool to compose and send the email]
```

## Development

### Build
```bash
npm run build
```

### Watch Mode
```bash
npm run watch
```

### Development Mode
```bash
npm run dev
```

## Project Structure

```
office-claude/
├── src/
│   ├── index.ts           # MCP server entry point
│   ├── graph-client.ts    # Microsoft Graph client setup
│   └── tools/
│       ├── email.ts       # Email tool implementations
│       ├── calendar.ts    # Calendar tool implementations
│       └── todo.ts        # To Do tool implementations
├── dist/                  # Compiled JavaScript output
├── .env.example          # Environment variable template
├── SETUP.md              # Detailed setup instructions
└── README.md             # This file
```

## Requirements

- Node.js 18 or higher
- Microsoft 365 account (personal or work/school)
- Azure AD app registration (see [SETUP.md](SETUP.md))

## Authentication

This server supports two authentication methods:

1. **Client Credentials Flow**: Best for automated scenarios (requires client secret)
2. **Device Code Flow**: Simpler for personal use (interactive browser authentication)

See [SETUP.md](SETUP.md) for detailed authentication setup instructions.

## Security

- Never commit your `.env` file
- Store secrets securely
- Rotate client secrets regularly
- Use minimum required permissions
- For production, consider Azure Key Vault

## Troubleshooting

See the Troubleshooting section in [SETUP.md](SETUP.md) for common issues and solutions.

## License

MIT

## Contributing

Contributions are welcome! Please feel free to submit issues or pull requests.

## Support

For issues or questions:
- Check [SETUP.md](SETUP.md) for setup help
- Review Microsoft Graph API documentation: https://docs.microsoft.com/graph
- Open an issue on GitHub

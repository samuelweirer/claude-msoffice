# Microsoft 365 MCP Server Setup Guide

This guide will walk you through setting up Azure AD authentication for the Microsoft 365 MCP Server.

## Prerequisites

- A Microsoft 365 account (personal or work/school account)
- Access to Azure Portal (https://portal.azure.com)
- Node.js 18+ installed

## Step 1: Register an Azure AD Application

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** (or **Microsoft Entra ID**)
3. Click **App registrations** in the left sidebar
4. Click **+ New registration**
5. Fill in the registration form:
   - **Name**: `Microsoft 365 MCP Server` (or any name you prefer)
   - **Supported account types**: Choose based on your needs:
     - **Single tenant**: Only your organization
     - **Multi-tenant**: Any organization
     - **Multi-tenant + personal accounts**: Any organization or personal Microsoft accounts (recommended for personal use)
   - **Redirect URI**: Leave blank for now
6. Click **Register**

## Step 2: Note Your Application IDs

After registration, you'll see the application overview page. Note down:

- **Application (client) ID**: This is your `CLIENT_ID`
- **Directory (tenant) ID**: This is your `TENANT_ID`

## Step 3: Create a Client Secret

1. In your app registration, click **Certificates & secrets** in the left sidebar
2. Under **Client secrets**, click **+ New client secret**
3. Add a description (e.g., "MCP Server Secret")
4. Choose an expiration period (recommended: 24 months)
5. Click **Add**
6. **IMPORTANT**: Copy the **Value** immediately - this is your `CLIENT_SECRET`
   - You won't be able to see it again!

## Step 4: Configure API Permissions

1. Click **API permissions** in the left sidebar
2. Click **+ Add a permission**
3. Select **Microsoft Graph**
4. Choose **Delegated permissions** (for user context)
5. Add the following permissions:
   - **Mail.ReadWrite**: Read and write access to user mail
   - **Mail.Send**: Send mail as a user
   - **Calendars.ReadWrite**: Read and write access to calendars
   - **Tasks.ReadWrite**: Read and write tasks
   - **offline_access**: Maintain access to data
   - **User.Read**: Sign in and read user profile

6. Click **Add permissions**
7. **Important**: Click **Grant admin consent** (if you're an admin) or request admin consent from your organization

## Step 5: Configure the MCP Server

1. Copy the `.env.example` file to `.env`:
   ```bash
   cp .env.example .env
   ```

2. Edit the `.env` file and fill in your values:
   ```env
   TENANT_ID=your-tenant-id-here
   CLIENT_ID=your-client-id-here
   CLIENT_SECRET=your-client-secret-here
   USE_DEVICE_CODE_FLOW=false
   ```

## Alternative: Device Code Flow (Simpler for Personal Use)

If you want a simpler setup without client secrets:

1. In Azure AD app registration, go to **Authentication**
2. Click **+ Add a platform** → **Mobile and desktop applications**
3. Check the box for `https://login.microsoftonline.com/common/oauth2/nativeclient`
4. Click **Configure**
5. In **API permissions**, ensure you have the permissions listed in Step 4
6. In your `.env` file, set:
   ```env
   TENANT_ID=your-tenant-id-here
   CLIENT_ID=your-client-id-here
   USE_DEVICE_CODE_FLOW=true
   ```

With device code flow, you'll be prompted to authenticate via a browser when the server first runs.

## Step 6: Install Dependencies

```bash
npm install
```

## Step 7: Build the Project

```bash
npm run build
```

## Step 8: Configure Claude Code

Add the MCP server to your Claude Code configuration:

### On Windows
Edit `%APPDATA%\Claude\claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "microsoft365": {
      "command": "node",
      "args": ["C:\\Users\\wesa.ITEAS\\OneDrive - ITEAS GmbH\\claude\\office-claude\\dist\\index.js"]
    }
  }
}
```

### On macOS/Linux
Edit `~/Library/Application Support/Claude/claude_desktop_config.json` (macOS) or `~/.config/claude/claude_desktop_config.json` (Linux):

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

## Step 9: Restart Claude Code

Restart Claude Code to load the MCP server. The server will now be available for use!

## Troubleshooting

### Authentication Errors

- **Error: "AADSTS700016: Application not found"**: Make sure your CLIENT_ID is correct
- **Error: "AADSTS7000215: Invalid client secret"**: Your CLIENT_SECRET is wrong or expired
- **Error: "Insufficient privileges"**: You need to grant admin consent for the API permissions

### Permission Issues

If you get "Access denied" errors when using tools:
1. Go to Azure Portal → Your App → API permissions
2. Verify all required permissions are listed
3. Ensure admin consent is granted (green checkmarks)

### Device Code Flow Not Working

1. Make sure you added the redirect URI in Authentication settings
2. Ensure `USE_DEVICE_CODE_FLOW=true` in your `.env` file
3. Follow the authentication prompt in your terminal when the server starts

## Security Notes

- **Never commit your `.env` file** to version control
- Store your client secret securely
- Rotate client secrets periodically
- Use the minimum required API permissions
- For production use, consider using Azure Key Vault for secrets

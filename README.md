# Microsoft Authentication Service

A centralized authentication service for Microsoft Graph API integration with LibreChat MCP servers.

## Overview

This service handles OAuth 2.0 authentication flow for Microsoft 365 services, providing:
- User authentication via Microsoft OAuth
- Token management with automatic refresh
- Multi-user support with persistent token storage
- RESTful API for MCP servers to check auth status and retrieve tokens

## Features

✅ **OAuth 2.0 Flow**: Complete authorization code flow with PKCE support  
✅ **Automatic Token Refresh**: No need for users to repeatedly log in  
✅ **Proactive Token Refresh**: Tokens refreshed 5 minutes before expiry  
✅ **MongoDB Persistence**: Tokens survive service restarts  
✅ **Multi-User Support**: Each LibreChat user has their own tokens  
✅ **Comprehensive Scopes**: Access to Mail, Calendar, Files, Teams, and more  

## Quick Start

### 1. Prerequisites

- Node.js 14+ installed
- MongoDB running (local or remote)
- Microsoft Azure App Registration with:
  - Client ID
  - Client Secret
  - Redirect URI configured

### 2. Environment Setup

Create a `.env` file:

```bash
# Microsoft OAuth Configuration
MS_CLIENT_ID=your_client_id_here
MS_CLIENT_SECRET=your_client_secret_here
MS_REDIRECT_URI=http://localhost:3333/auth/callback

# MongoDB Configuration
MONGO_URI=mongodb://mongodb:27017/librechat

# Server Configuration
PORT=3333
```

### 3. Azure App Registration

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to "App registrations" → "New registration"
3. Configure:
   - **Name**: LibreChat Microsoft Auth
   - **Supported account types**: Accounts in any organizational directory and personal Microsoft accounts
   - **Redirect URI**: `http://localhost:3333/auth/callback` (or your configured URL)
4. After creation:
   - Copy the **Application (client) ID** → `MS_CLIENT_ID`
   - Go to "Certificates & secrets" → Create new client secret → Copy value → `MS_CLIENT_SECRET`
5. Go to "API permissions":
   - Add permissions for Microsoft Graph (delegated)
   - Add all scopes you need (see Scopes section below)
   - Grant admin consent (if required by your org)

### 4. Install Dependencies

```bash
npm install
```

Required dependencies:
- `dotenv` - Environment variable management
- `mongoose` - MongoDB ODM

### 5. Run the Service

```bash
node auth-server.js
```

The service will start on port 3333 (or your configured PORT).

## API Endpoints

### Initiate Authentication
```http
GET /auth/initiate?userId=USER_ID
```
Starts the OAuth flow for a user. Returns an `authUrl` to redirect the user to.

**Response:**
```json
{
  "success": true,
  "authUrl": "https://login.microsoftonline.com/...",
  "hasValidTokens": false
}
```

### Check Authentication Status
```http
GET /auth/status?userId=USER_ID
```
Checks if a user has valid tokens. Automatically refreshes if expired.

**Response:**
```json
{
  "success": true,
  "hasValidTokens": true
}
```

### Get User Tokens
```http
GET /auth/tokens?userId=USER_ID
```
Retrieves user's access token. Automatically refreshes if expired.

**Response:**
```json
{
  "success": true,
  "tokens": {
    "access_token": "eyJ0eXAi...",
    "refresh_token": "0.AXsAe...",
    "expires_at": 1678901234567,
    "scope": "User.Read Mail.Read...",
    "token_type": "Bearer"
  }
}
```

### Refresh Token
```http
GET /auth/refresh?userId=USER_ID
```
Manually triggers token refresh. Useful for testing.

**Response:**
```json
{
  "success": true,
  "message": "Token refreshed successfully",
  "tokens": { ... }
}
```

### Logout User
```http
GET /auth/logout?userId=USER_ID
```
Deletes all tokens for the user.

**Response:**
```json
{
  "success": true,
  "message": "User logged out successfully"
}
```

### OAuth Callback (Internal)
```http
GET /auth/callback?code=...&state=...
```
OAuth redirect endpoint. Called by Microsoft after user authenticates.

## OAuth Scopes

The service requests the following Microsoft Graph API scopes:

| Scope | Description |
|-------|-------------|
| `offline_access` | **Required for refresh tokens** |
| `User.Read` | Read user profile |
| `Mail.Read` | Read user mail |
| `Mail.Send` | Send mail as user |
| `Calendars.Read` | Read user calendars |
| `Calendars.ReadWrite` | Read and write user calendars |
| `Contacts.Read` | Read user contacts |
| `Files.Read` | Read user files |
| `Files.ReadWrite` | Read and write user files |
| `Tasks.Read` | Read user tasks |
| `Tasks.ReadWrite` | Read and write user tasks |
| `Chat.Read` | Read user chats |
| `Chat.ReadWrite` | Read and write user chats |
| `Team.ReadBasic.All` | Read basic team info |
| `Sites.Read.All` | Read SharePoint sites |
| `Sites.ReadWrite.All` | Read and write SharePoint sites |

## Token Refresh

The service implements automatic token refresh. See [REFRESH_TOKENS.md](./REFRESH_TOKENS.md) for detailed documentation.

**Key Points:**
- Access tokens expire after ~1 hour
- Refresh tokens can last months
- Tokens are automatically refreshed when expired
- Proactive refresh happens 5 minutes before expiry
- Users stay logged in indefinitely (until they logout)

## Integration with MCP Servers

MCP servers can integrate with this auth service using the `AuthServiceClient`:

```typescript
import { AuthServiceClient } from './auth-service-client.js';

const authClient = new AuthServiceClient('http://microsoft-auth-service:3333');

// Set user ID (from LibreChat)
authClient.setUserId(userId);

// Check if user is authenticated
const isAuthenticated = await authClient.checkAuthenticationStatus(userId);

// Get access token for API calls
const tokens = await authClient.getUserTokens(userId);
const accessToken = tokens.access_token;

// Use token for Microsoft Graph API
const response = await fetch('https://graph.microsoft.com/v1.0/me', {
  headers: {
    'Authorization': `Bearer ${accessToken}`
  }
});
```

## Database Schema

Tokens are stored in MongoDB with the following schema:

```javascript
{
  userId: String,           // LibreChat user ID
  access_token: String,     // Current access token
  refresh_token: String,    // Refresh token
  expires_at: Number,       // Unix timestamp
  scope: String,            // Granted scopes
  token_type: String,       // "Bearer"
  created_at: Date,         // First authentication
  updated_at: Date          // Last token refresh
}
```

Collection name: `microsofttokens`

## Docker Deployment

```dockerfile
FROM node:18-alpine

WORKDIR /app

COPY package*.json ./
RUN npm install --production

COPY auth-server.js ./

ENV PORT=3333
EXPOSE 3333

CMD ["node", "auth-server.js"]
```

## Security Best Practices

1. **Never expose client secret**: Keep it in environment variables
2. **Use HTTPS in production**: Redirect URI should use https://
3. **Secure MongoDB**: Use authentication and network isolation
4. **Token storage**: MongoDB tokens are only as secure as your DB
5. **Rotate secrets**: Periodically rotate your client secret
6. **Monitor access**: Log all authentication attempts
7. **Implement rate limiting**: Prevent brute force attacks (future enhancement)

## Troubleshooting

### "No authorization code provided"
- Check your redirect URI matches exactly in Azure
- Verify the OAuth flow is completing successfully

### "Token refresh failed"
- User may need to re-authenticate
- Check if user revoked app permissions in Microsoft account
- Verify client secret is correct

### "Failed to connect to MongoDB"
- Check MongoDB is running: `mongosh mongodb://localhost:27017`
- Verify MONGO_URI is correct
- Check network connectivity

### "No valid user ID provided"
- Ensure LibreChat is properly substituting `{{LIBRECHAT_USER_ID}}`
- Check MCP server configuration in `librechat.yaml`

## Development

### Running in Development
```bash
# Install dependencies
npm install

# Run with nodemon for auto-reload
npx nodemon auth-server.js

# Or run normally
node auth-server.js
```

### Testing
```bash
# Test authentication flow
curl "http://localhost:3333/auth/initiate?userId=test_user"

# Check status
curl "http://localhost:3333/auth/status?userId=test_user"

# Get tokens
curl "http://localhost:3333/auth/tokens?userId=test_user"
```

## Architecture

```
┌─────────────────┐
│   LibreChat     │
│   (Frontend)    │
└────────┬────────┘
         │
         │ MCP Tool Call
         ▼
┌─────────────────┐
│   MCP Server    │
│ (ms365-mcp)     │
└────────┬────────┘
         │
         │ HTTP Request
         ▼
┌─────────────────┐      ┌─────────────────┐
│  Auth Service   │◄────►│    MongoDB      │
│  (this service) │      │  (Token Store)  │
└────────┬────────┘      └─────────────────┘
         │
         │ OAuth Flow
         ▼
┌─────────────────┐
│   Microsoft     │
│   OAuth 2.0     │
└─────────────────┘
```

## Contributing

When contributing to this service:
1. Follow the existing code style
2. Test authentication flow thoroughly
3. Update documentation for any API changes
4. Ensure backward compatibility
5. Add logging for debugging

## License

This service is part of the LibreChat project.

## Support

For issues or questions:
1. Check [REFRESH_TOKENS.md](./REFRESH_TOKENS.md) for token refresh details
2. Review troubleshooting section above
3. Check server logs for error messages
4. Verify Azure app registration configuration

## Changelog

### v1.1.0 (Current)
- ✅ Implemented automatic token refresh
- ✅ Added proactive token refresh (5 min before expiry)
- ✅ Added `/auth/refresh` endpoint
- ✅ Improved error handling and logging
- ✅ Added comprehensive documentation

### v1.0.0
- Initial release
- OAuth 2.0 authorization code flow
- MongoDB token persistence
- Multi-user support




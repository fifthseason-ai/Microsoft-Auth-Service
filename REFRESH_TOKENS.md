# Refresh Token Implementation

## Overview

The Microsoft Authentication Service now implements automatic token refresh functionality, eliminating the need for users to repeatedly log in when their access tokens expire.

## Features

### 1. **Automatic Token Refresh**
- When an access token expires, the service automatically uses the refresh token to obtain a new access token
- This happens transparently without user intervention
- Users stay authenticated indefinitely (until they explicitly log out or the refresh token is revoked)

### 2. **Proactive Token Refresh**
- Tokens are proactively refreshed 5 minutes before they expire
- This prevents API calls from failing due to expired tokens
- Ensures seamless user experience without interruptions

### 3. **Persistent Token Storage**
- All tokens (access and refresh) are stored in MongoDB
- Tokens persist across service restarts
- Multi-user support with user-specific token storage

## API Endpoints

### GET /auth/tokens
```
GET /auth/tokens?userId=USER_ID
```
- Retrieves user tokens
- **Automatically refreshes if expired**
- Returns fresh tokens to the client

### GET /auth/refresh
```
GET /auth/refresh?userId=USER_ID
```
- Manually triggers token refresh
- Useful for testing or force-refreshing tokens
- Returns new tokens immediately

### GET /auth/status
```
GET /auth/status?userId=USER_ID
```
- Checks authentication status
- **Automatically refreshes if expired**
- Returns whether user has valid tokens

## How It Works

### Initial Authentication Flow
1. User initiates authentication via `/auth/initiate`
2. User is redirected to Microsoft login page
3. After successful login, Microsoft redirects to `/auth/callback` with authorization code
4. Service exchanges code for **both** access token and refresh token
5. Both tokens are saved to MongoDB with expiration time

### Token Refresh Flow
1. When `/auth/tokens` or `/auth/status` is called:
   - Service checks if token is expired or expiring soon (< 5 minutes)
   - If yes, automatically calls `refreshAccessToken(userId)`
   
2. `refreshAccessToken` function:
   - Retrieves refresh token from MongoDB
   - Makes POST request to Microsoft token endpoint with `grant_type=refresh_token`
   - Receives new access token (and sometimes new refresh token)
   - Updates MongoDB with new tokens and new expiration time
   - Returns fresh tokens to caller

### Token Expiration Handling
- **Expired token**: Automatically refreshed before returning to client
- **Token expiring soon** (< 5 minutes): Proactively refreshed in background
- **No refresh token**: User must re-authenticate via login flow
- **Refresh failed**: Returns error, user must re-authenticate

## Configuration

### Required Environment Variables
```bash
MS_CLIENT_ID=your_client_id
MS_CLIENT_SECRET=your_client_secret
MS_REDIRECT_URI=http://localhost:3333/auth/callback
MONGO_URI=mongodb://mongodb:27017/librechat
```

### Required OAuth Scopes
The service requests the `offline_access` scope, which is **required** for refresh tokens:

```javascript
scopes: [
  'offline_access',  // Required for refresh tokens!
  'User.Read',
  'Mail.Read',
  'Mail.Send',
  // ... other scopes
]
```

## MongoDB Schema

```javascript
{
  userId: String,           // Unique user identifier
  access_token: String,     // Current access token
  refresh_token: String,    // Refresh token (persists longer)
  expires_at: Number,       // Unix timestamp when access token expires
  scope: String,            // Granted OAuth scopes
  token_type: String,       // Usually "Bearer"
  created_at: Date,         // When token was first created
  updated_at: Date          // When token was last refreshed
}
```

## Client Integration

The auth-service-client automatically benefits from refresh tokens:

```typescript
// Get tokens - automatically refreshed if expired
const tokens = await authClient.getUserTokens(userId);

// Check status - automatically refreshed if expired
const isAuthenticated = await authClient.checkAuthenticationStatus(userId);
```

## Benefits for Users

1. **No Repeated Logins**: Users authenticate once and stay logged in
2. **Seamless Experience**: Token refresh happens transparently
3. **No Service Interruptions**: Proactive refresh prevents API failures
4. **Secure**: Refresh tokens are stored securely in MongoDB
5. **Multi-User Support**: Each user has their own tokens

## Security Considerations

1. **Refresh Token Storage**: Stored in MongoDB, protected by MongoDB security
2. **Token Rotation**: Microsoft may issue new refresh tokens during refresh
3. **Token Expiration**: Access tokens typically expire in 1 hour; refresh tokens can last months
4. **Revocation**: Users can revoke access via Microsoft account settings
5. **Logout**: Calling `/auth/logout` deletes all tokens for the user

## Testing

### Test Token Refresh
```bash
# 1. Authenticate a user
curl "http://localhost:3333/auth/initiate?userId=test_user"

# 2. Check status (will refresh if expired)
curl "http://localhost:3333/auth/status?userId=test_user"

# 3. Manually trigger refresh
curl "http://localhost:3333/auth/refresh?userId=test_user"

# 4. Get tokens (auto-refreshed if needed)
curl "http://localhost:3333/auth/tokens?userId=test_user"
```

### Monitor Logs
The service logs all refresh operations:
```
Token expired for user test_user, attempting refresh...
Refreshing access token for user test_user...
Access token refreshed successfully for user test_user
```

## Troubleshooting

### Refresh Token Not Found
- User needs to re-authenticate
- May happen if tokens were manually deleted from database
- Solution: Call `/auth/initiate` again

### Refresh Failed
- Refresh token may be expired or revoked
- User revoked app permissions in Microsoft account
- Solution: User must re-authenticate

### Proactive Refresh Not Working
- Check server logs for errors
- Verify MongoDB connection is stable
- Ensure `expires_in` is being properly parsed from Microsoft response

## Comparison: Before vs After

### Before (No Refresh Tokens)
```
User authenticates → Access token expires (1 hour) → User must login again
```

### After (With Refresh Tokens)
```
User authenticates → Access token expires (1 hour) → Auto-refresh → User stays logged in indefinitely
```

## Future Enhancements

Possible future improvements:
1. Background job to proactively refresh all expiring tokens
2. Token refresh queue for high-traffic scenarios
3. Metrics/monitoring for refresh success/failure rates
4. Configurable refresh timing (currently 5 minutes before expiry)
5. Refresh token rotation for enhanced security

## References

- [Microsoft Identity Platform - Refresh Tokens](https://learn.microsoft.com/en-us/azure/active-directory/develop/v2-oauth2-auth-code-flow#refresh-the-access-token)
- [OAuth 2.0 RFC 6749 - Refresh Tokens](https://datatracker.ietf.org/doc/html/rfc6749#section-1.5)




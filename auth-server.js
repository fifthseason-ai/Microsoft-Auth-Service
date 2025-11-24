#!/usr/bin/env node
const http = require('http');
const url = require('url');
const querystring = require('querystring');
const https = require('https');
const path = require('path');
const mongoose = require('mongoose');

// Load environment variables from .env file
require('dotenv').config();

// Log to console
console.log('Starting Microsoft Authentication Service');

// Authentication configuration
const AUTH_CONFIG = {
  clientId: process.env.MS_CLIENT_ID || '',
  clientSecret: process.env.MS_CLIENT_SECRET || '',
  redirectUri: process.env.MS_REDIRECT_URI || 'http://localhost:3333/auth/callback',
  scopes: [
    'offline_access',
    'User.Read',
    'Mail.Read',
    'Mail.Send',
    'Calendars.Read',
    'Calendars.ReadWrite',
    'Contacts.Read',
    'Files.Read',
    'Files.ReadWrite',
    'Tasks.Read',
    'Tasks.ReadWrite',
    'Chat.Read',
    'Chat.ReadWrite',
    'Team.ReadBasic.All',
    'Sites.Read.All',
    'Sites.ReadWrite.All',
  ],
  tokenStorePath: path.join(
    process.env.HOME || process.env.USERPROFILE,
    '.microsoft-auth-tokens.json',
  ),
};

// MongoDB connection
async function connectToDatabase() {
  if (mongoose.connection.readyState === 1) {
    return;
  }
  try {
    const mongoUrl = process.env.MONGO_URI || 'mongodb://mongodb:27017/librechat';
    await mongoose.connect(mongoUrl);
    console.log('Connected to LibreChat MongoDB');
  } catch (error) {
    console.error('Failed to connect to MongoDB:', error.message);
  }
}

// MicrosoftToken Schema
const microsoftTokenSchema = new mongoose.Schema({
  userId: { type: String, required: true, unique: true },
  access_token: String,
  refresh_token: String,
  expires_at: Number,
  scope: String,
  token_type: String,
  created_at: { type: Date, default: Date.now },
  updated_at: { type: Date, default: Date.now },
});

// Update the updated_at field before saving
microsoftTokenSchema.pre('save', function (next) {
  this.updated_at = new Date();
  next();
});

const MicrosoftToken = mongoose.model('MicrosoftToken', microsoftTokenSchema);

// Create HTTP server
const server = http.createServer((req, res) => {
  const parsedUrl = url.parse(req.url, true);
  const pathname = parsedUrl.pathname;

  console.log(`Request received: ${pathname}`);

  if (pathname === '/auth/callback') {
    const query = parsedUrl.query;

    if (query.error) {
      console.error(`Authentication error: ${query.error} - ${query.error_description}`);
      res.writeHead(400, { 'Content-Type': 'text/html' });
      res.end(`
        <html>
          <head>
            <title>Authentication Error</title>
            <style>
              body { font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px; }
              h1 { color: #d9534f; }
              .error-box { background-color: #f8d7da; border: 1px solid #f5c6cb; padding: 15px; border-radius: 4px; }
            </style>
          </head>
          <body>
            <h1>Authentication Error</h1>
            <div class="error-box">
              <p><strong>Error:</strong> ${query.error}</p>
              <p><strong>Description:</strong> ${query.error_description || 'No description provided'}</p>
            </div>
            <p>Please close this window and try again.</p>
          </body>
        </html>
      `);
      return;
    }

    if (query.code) {
      console.log('Authorization code received, exchanging for tokens...');

      // Extract user ID from state
      let userId = null;
      try {
        if (query.state) {
          const stateData = JSON.parse(query.state);
          userId = stateData.userId;
        }
      } catch (e) {
        console.error('Error parsing state parameter:', e);
      }

      if (!userId) {
        console.error('No user ID found in state parameter');
        res.writeHead(400, { 'Content-Type': 'text/html' });
        res.end(`
          <html>
            <head>
              <title>Authentication Error</title>
              <style>
                body { font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px; }
                h1 { color: #d9534f; }
                .error-box { background-color: #f8d7da; border: 1px solid #f5c6cb; padding: 15px; border-radius: 4px; }
              </style>
            </head>
            <body>
              <h1>Authentication Error</h1>
              <div class="error-box">
                <p>Unable to identify user. Please try authenticating again.</p>
              </div>
              <p>Please close this window and try again.</p>
            </body>
          </html>
        `);
        return;
      }

      console.log(`Processing authentication for user: ${userId}`);

      // Exchange code for tokens
      exchangeCodeForTokens(query.code, userId)
        .then(() => {
          console.log('Token exchange successful');
          res.writeHead(200, { 'Content-Type': 'text/html' });
          res.end(`
            <html>
              <head>
                <title>Authentication Successful</title>
                <style>
                  body { font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px; }
                  h1 { color: #5cb85c; }
                  .success-box { background-color: #d4edda; border: 1px solid #c3e6cb; padding: 15px; border-radius: 4px; }
                </style>
              </head>
              <body>
                <h1>Authentication Successful!</h1>
                <div class="success-box">
                  <p>You have successfully authenticated with Microsoft Graph API.</p>
                  <p>The access token has been saved securely.</p>
                </div>
                <p>You can now close this window and return to Chat.</p>
              </body>
            </html>
          `);
        })
        .catch((error) => {
          console.error(`Token exchange error: ${error.message}`);
          res.writeHead(500, { 'Content-Type': 'text/html' });
          res.end(`
            <html>
              <head>
                <title>Token Exchange Error</title>
                <style>
                  body { font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px; }
                  h1 { color: #d9534f; }
                  .error-box { background-color: #f8d7da; border: 1px solid #f5c6cb; padding: 15px; border-radius: 4px; }
                </style>
              </head>
              <body>
                <h1>Token Exchange Error</h1>
                <div class="error-box">
                  <p>${error.message}</p>
                </div>
                <p>Please close this window and try again.</p>
              </body>
            </html>
          `);
        });
    } else {
      console.error('No authorization code provided');
      res.writeHead(400, { 'Content-Type': 'text/html' });
      res.end(`
        <html>
          <head>
            <title>Missing Authorization Code</title>
            <style>
              body { font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px; }
              h1 { color: #d9534f; }
              .error-box { background-color: #f8d7da; border: 1px solid #f5c6cb; padding: 15px; border-radius: 4px; }
            </style>
          </head>
          <body>
            <h1>Missing Authorization Code</h1>
            <div class="error-box">
              <p>No authorization code was provided in the callback.</p>
            </div>
            <p>Please close this window and try again.</p>
          </body>
        </html>
      `);
    }
  } else if (pathname === '/auth/initiate') {
    // Initiate authentication flow
    const query = parsedUrl.query;
    const userId = query.userId;

    if (!userId) {
      res.writeHead(400, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'userId parameter is required' }));
      return;
    }

    console.log(`Initiating authentication for user: ${userId}`);

    // Check if user already has valid tokens
    checkUserTokens(userId)
      .then((hasValidTokens) => {
        if (hasValidTokens) {
          console.log(`User ${userId} already has valid tokens`);
          res.writeHead(200, { 'Content-Type': 'application/json' });
          res.end(
            JSON.stringify({
              success: true,
              message: 'User already authenticated',
              hasValidTokens: true,
            }),
          );
          return;
        }

        // Generate authorization URL
        const state = JSON.stringify({ userId });
        const authUrl =
          `https://login.microsoftonline.com/common/oauth2/v2.0/authorize?` +
          `client_id=${AUTH_CONFIG.clientId}&` +
          `response_type=code&` +
          `redirect_uri=${encodeURIComponent(AUTH_CONFIG.redirectUri)}&` +
          `scope=${encodeURIComponent(AUTH_CONFIG.scopes.join(' '))}&` +
          `state=${encodeURIComponent(state)}`;

        console.log(`Redirecting user ${userId} to Microsoft OAuth`);
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(
          JSON.stringify({
            success: true,
            authUrl: authUrl,
            hasValidTokens: false,
          }),
        );
      })
      .catch((error) => {
        console.error(`Error checking user tokens: ${error.message}`);
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: error.message }));
      });
  } else if (pathname === '/auth/status') {
    // Check authentication status
    const query = parsedUrl.query;
    const userId = query.userId;

    if (!userId) {
      res.writeHead(400, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'userId parameter is required' }));
      return;
    }

    checkUserTokens(userId)
      .then((hasValidTokens) => {
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(
          JSON.stringify({
            success: true,
            hasValidTokens: hasValidTokens,
          }),
        );
      })
      .catch((error) => {
        console.error(`Error checking user tokens: ${error.message}`);
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: error.message }));
      });
  } else if (pathname === '/auth/tokens') {
    // Get user tokens
    const query = parsedUrl.query;
    const userId = query.userId;

    if (!userId) {
      res.writeHead(400, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'userId parameter is required' }));
      return;
    }

    getUserTokens(userId)
      .then((tokens) => {
        if (tokens) {
          res.writeHead(200, { 'Content-Type': 'application/json' });
          res.end(
            JSON.stringify({
              success: true,
              tokens: tokens,
            }),
          );
        } else {
          res.writeHead(404, { 'Content-Type': 'application/json' });
          res.end(
            JSON.stringify({
              success: false,
              error: 'No tokens found for user',
            }),
          );
        }
      })
      .catch((error) => {
        console.error(`Error getting user tokens: ${error.message}`);
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: error.message }));
      });
  } else if (pathname === '/auth/logout') {
    // Logout user
    const query = parsedUrl.query;
    const userId = query.userId;

    if (!userId) {
      res.writeHead(400, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'userId parameter is required' }));
      return;
    }

    logoutUser(userId)
      .then(() => {
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(
          JSON.stringify({
            success: true,
            message: 'User logged out successfully',
          }),
        );
      })
      .catch((error) => {
        console.error(`Error logging out user: ${error.message}`);
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: error.message }));
      });
  } else if (pathname === '/auth/refresh') {
    // Manually refresh user tokens
    const query = parsedUrl.query;
    const userId = query.userId;

    if (!userId) {
      res.writeHead(400, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'userId parameter is required' }));
      return;
    }

    refreshAccessToken(userId)
      .then((tokens) => {
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(
          JSON.stringify({
            success: true,
            message: 'Token refreshed successfully',
            tokens: tokens,
          }),
        );
      })
      .catch((error) => {
        console.error(`Error refreshing token: ${error.message}`);
        res.writeHead(500, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: error.message }));
      });
  } else if (pathname === '/') {
    // Root path - provide instructions
    res.writeHead(200, { 'Content-Type': 'text/html' });
    res.end(`
      <html>
        <head>
          <title>Microsoft Authentication Service</title>
          <style>
            body { font-family: Arial, sans-serif; max-width: 800px; margin: 0 auto; padding: 20px; }
            h1 { color: #0078d4; }
            .info-box { background-color: #e7f6fd; border: 1px solid #b3e0ff; padding: 15px; border-radius: 4px; }
            code { background: #f4f4f4; padding: 2px 4px; border-radius: 4px; }
          </style>
        </head>
        <body>
          <h1>Microsoft Authentication Service</h1>
          <div class="info-box">
            <p>This service handles Microsoft Graph API authentication for MCP servers.</p>
            <p><strong>Endpoints:</strong></p>
            <ul>
              <li><code>GET /auth/initiate?userId=USER_ID</code> - Start authentication flow</li>
              <li><code>GET /auth/status?userId=USER_ID</code> - Check authentication status</li>
              <li><code>GET /auth/tokens?userId=USER_ID</code> - Get user tokens (auto-refreshes if expired)</li>
              <li><code>GET /auth/refresh?userId=USER_ID</code> - Manually refresh access token</li>
              <li><code>GET /auth/logout?userId=USER_ID</code> - Logout user</li>
              <li><code>GET /auth/callback</code> - OAuth callback (internal)</li>
            </ul>
            <p><strong>Features:</strong></p>
            <ul>
              <li>Automatic token refresh when expired</li>
              <li>Proactive token refresh 5 minutes before expiration</li>
              <li>Persistent token storage in MongoDB</li>
            </ul>
          </div>
          <p>Server is running at http://localhost:3334</p>
        </body>
      </html>
    `);
  } else {
    // Not found
    res.writeHead(404, { 'Content-Type': 'text/html' });
    res.end(`
      <html>
        <head>
          <title>Not Found</title>
          <style>
            body { font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px; }
            h1 { color: #d9534f; }
          </style>
        </head>
        <body>
          <h1>404 - Not Found</h1>
          <p>The requested resource was not found.</p>
        </body>
      </html>
    `);
  }
});

// Helper functions
async function refreshAccessToken(userId) {
  try {
    await connectToDatabase();
    const token = await MicrosoftToken.findOne({ userId });

    if (!token || !token.refresh_token) {
      throw new Error('No refresh token found for user');
    }

    console.log(`Refreshing access token for user ${userId}...`);

    return new Promise((resolve, reject) => {
      const postData = querystring.stringify({
        client_id: AUTH_CONFIG.clientId,
        client_secret: AUTH_CONFIG.clientSecret,
        refresh_token: token.refresh_token,
        grant_type: 'refresh_token',
        scope: AUTH_CONFIG.scopes.join(' '),
      });

      const options = {
        hostname: 'login.microsoftonline.com',
        path: '/common/oauth2/v2.0/token',
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
          'Content-Length': Buffer.byteLength(postData),
        },
      };

      const req = https.request(options, (res) => {
        let data = '';

        res.on('data', (chunk) => {
          data += chunk;
        });

        res.on('end', async () => {
          if (res.statusCode >= 200 && res.statusCode < 300) {
            try {
              const tokenResponse = JSON.parse(data);

              // Calculate expiration time
              const expiresAt = Date.now() + tokenResponse.expires_in * 1000;

              // Update token document in MongoDB
              await MicrosoftToken.findOneAndUpdate(
                { userId },
                {
                  access_token: tokenResponse.access_token,
                  refresh_token: tokenResponse.refresh_token || token.refresh_token,
                  expires_at: expiresAt,
                  scope: tokenResponse.scope,
                  token_type: tokenResponse.token_type,
                },
                { new: true },
              );

              console.log(`Access token refreshed successfully for user ${userId}`);
              resolve({
                access_token: tokenResponse.access_token,
                refresh_token: tokenResponse.refresh_token || token.refresh_token,
                expires_at: expiresAt,
                scope: tokenResponse.scope,
                token_type: tokenResponse.token_type,
              });
            } catch (error) {
              console.error(`Error parsing refresh token response: ${error.message}`);
              reject(error);
            }
          } else {
            console.error(`Token refresh failed with status ${res.statusCode}: ${data}`);
            reject(new Error(`Token refresh failed: ${res.statusCode} ${data}`));
          }
        });
      });

      req.on('error', (error) => {
        console.error(`Token refresh request error: ${error.message}`);
        reject(error);
      });

      req.write(postData);
      req.end();
    });
  } catch (error) {
    console.error(`Error refreshing token for user ${userId}:`, error);
    throw error;
  }
}

async function checkUserTokens(userId) {
  try {
    await connectToDatabase();
    const token = await MicrosoftToken.findOne({ userId });

    if (!token) {
      return false;
    }

    // Check if token is expired
    if (token.expires_at && Date.now() >= token.expires_at) {
      console.log(`Token expired for user ${userId}, attempting refresh...`);
      try {
        await refreshAccessToken(userId);
        return true; // Token successfully refreshed
      } catch (error) {
        console.error(`Failed to refresh token for user ${userId}:`, error);
        return false;
      }
    }

    // Check if token is about to expire (within 5 minutes)
    const fiveMinutesFromNow = Date.now() + 5 * 60 * 1000;
    if (token.expires_at && token.expires_at < fiveMinutesFromNow) {
      console.log(`Token expiring soon for user ${userId}, proactively refreshing...`);
      try {
        await refreshAccessToken(userId);
      } catch (error) {
        console.error(`Failed to proactively refresh token for user ${userId}:`, error);
        // Don't fail - the token is still technically valid
      }
    }

    return true;
  } catch (error) {
    console.error(`Error checking tokens for user ${userId}:`, error);
    return false;
  }
}

async function getUserTokens(userId) {
  try {
    await connectToDatabase();
    const token = await MicrosoftToken.findOne({ userId });

    if (!token) {
      return null;
    }

    // Check if token is expired
    if (token.expires_at && Date.now() >= token.expires_at) {
      console.log(`Token expired for user ${userId}, attempting refresh...`);
      try {
        const refreshedTokens = await refreshAccessToken(userId);
        return refreshedTokens;
      } catch (error) {
        console.error(`Failed to refresh token for user ${userId}:`, error);
        return null;
      }
    }

    // Check if token is about to expire (within 5 minutes) and proactively refresh
    const fiveMinutesFromNow = Date.now() + 5 * 60 * 1000;
    if (token.expires_at && token.expires_at < fiveMinutesFromNow) {
      console.log(`Token expiring soon for user ${userId}, proactively refreshing...`);
      try {
        const refreshedTokens = await refreshAccessToken(userId);
        return refreshedTokens;
      } catch (error) {
        console.error(`Failed to proactively refresh token for user ${userId}:`, error);
        // Don't fail - return the current token which is still technically valid
      }
    }

    return {
      access_token: token.access_token,
      refresh_token: token.refresh_token,
      expires_at: token.expires_at,
      scope: token.scope,
      token_type: token.token_type,
    };
  } catch (error) {
    console.error(`Error getting tokens for user ${userId}:`, error);
    return null;
  }
}

async function logoutUser(userId) {
  try {
    await connectToDatabase();
    await MicrosoftToken.deleteOne({ userId });
    console.log(`User ${userId} logged out successfully`);
  } catch (error) {
    console.error(`Error logging out user ${userId}:`, error);
    throw error;
  }
}

function exchangeCodeForTokens(code, userId) {
  return new Promise((resolve, reject) => {
    const postData = querystring.stringify({
      client_id: AUTH_CONFIG.clientId,
      client_secret: AUTH_CONFIG.clientSecret,
      code: code,
      redirect_uri: AUTH_CONFIG.redirectUri,
      grant_type: 'authorization_code',
      scope: AUTH_CONFIG.scopes.join(' '),
    });

    const options = {
      hostname: 'login.microsoftonline.com',
      path: '/common/oauth2/v2.0/token',
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'Content-Length': Buffer.byteLength(postData),
      },
    };

    const req = https.request(options, (res) => {
      let data = '';

      res.on('data', (chunk) => {
        data += chunk;
      });

      res.on('end', () => {
        if (res.statusCode >= 200 && res.statusCode < 300) {
          try {
            const tokenResponse = JSON.parse(data);

            // Calculate expiration time (current time + expires_in seconds)
            const expiresAt = Date.now() + tokenResponse.expires_in * 1000;

            // Add expires_at for easier expiration checking
            tokenResponse.expires_at = expiresAt;

            // Save tokens to MongoDB
            (async () => {
              try {
                await connectToDatabase();

                // Update or create token document in MongoDB
                await MicrosoftToken.findOneAndUpdate(
                  { userId },
                  {
                    userId,
                    access_token: tokenResponse.access_token,
                    refresh_token: tokenResponse.refresh_token,
                    expires_at: expiresAt,
                    scope: tokenResponse.scope,
                    token_type: tokenResponse.token_type,
                  },
                  { upsert: true, new: true },
                );

                console.log(`Tokens saved for user ${userId}`);
                resolve(tokenResponse);
              } catch (error) {
                console.error(`Error saving tokens to MongoDB: ${error.message}`);
                reject(error);
              }
            })();
          } catch (error) {
            console.error(`Error parsing token response: ${error.message}`);
            reject(error);
          }
        } else {
          console.error(`Token exchange failed with status ${res.statusCode}: ${data}`);
          reject(new Error(`Token exchange failed: ${res.statusCode} ${data}`));
        }
      });
    });

    req.on('error', (error) => {
      console.error(`Token exchange request error: ${error.message}`);
      reject(error);
    });

    req.write(postData);
    req.end();
  });
}

// Start server
const PORT = process.env.PORT || 3333;
server.listen(PORT, () => {
  console.log(`Microsoft Authentication Service running on port ${PORT}`);
  console.log(`Auth callback URL: ${AUTH_CONFIG.redirectUri}`);
  console.log(`Make sure to set MS_CLIENT_ID and MS_CLIENT_SECRET environment variables`);
});

// Graceful shutdown
process.on('SIGTERM', () => {
  console.log('SIGTERM received, shutting down gracefully');
  server.close(() => {
    console.log('Server closed');
    process.exit(0);
  });
});

process.on('SIGINT', () => {
  console.log('SIGINT received, shutting down gracefully');
  server.close(() => {
    console.log('Server closed');
    process.exit(0);
  });
});

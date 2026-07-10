// Microsoft Graph API Client for authentication using MSAL Node
const { ConfidentialClientApplication } = require('@azure/msal-node');

// Store the MSAL application instance
let msalApp = null;

/**
 * Initialize the Microsoft Graph API client with authentication
 * @returns {boolean} True if initialization was successful
 */
function initializeGraphClient() {
  try {
    // Read environment variables for Graph API authentication
    const clientId = process.env.GRAPH_CLIENT_ID;
    const clientSecret = process.env.GRAPH_CLIENT_SECRET;
    const tenantId = process.env.GRAPH_TENANT_ID;
    
    // Validate required environment variables
    if (!clientId || !clientSecret || !tenantId) {
      console.warn('Warning: GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET, and GRAPH_TENANT_ID environment variables are not set.');
      console.warn('Microsoft Graph API client will not be initialized.');
      return false;
    }
    
    // Configure MSAL for confidential client application (client credentials flow)
    const msalConfig = {
      auth: {
        clientId: clientId,
        clientSecret: clientSecret,
        authority: `https://login.microsoftonline.com/${tenantId}`
      }
    };
    
    // Create the confidential client application
    msalApp = new ConfidentialClientApplication(msalConfig);
    
    console.log('Microsoft Graph API client initialized successfully');
    return true;
  } catch (error) {
    console.error('Failed to initialize Microsoft Graph API client:', error.message);
    return false;
  }
}

/**
 * Acquire an access token for Microsoft Graph API
 * @returns {Promise<string|null>} Access token or null if failed
 */
async function getGraphAccessToken() {
  if (!msalApp) {
    console.warn('Microsoft Graph API client not initialized. Call initializeGraphClient() first.');
    return null;
  }
  
  try {
    // Define the scope for Microsoft Graph API
    const graphScopes = ['https://graph.microsoft.com/.default'];
    
    // Acquire token using client credentials flow
    const tokenResponse = await msalApp.acquireTokenByClientCredential({
      scopes: graphScopes
    });
    
    return tokenResponse.accessToken;
  } catch (error) {
    console.error('Failed to acquire Microsoft Graph API access token:', error.message);
    return null;
  }
}

// Initialize the client when the module is loaded
initializeGraphClient();

// Export the getGraphAccessToken function for use in other modules
module.exports = {
  getGraphAccessToken
};
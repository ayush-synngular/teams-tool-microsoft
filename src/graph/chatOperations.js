// Microsoft Graph API Chat Operations
const axios = require('axios');
const { getGraphAccessToken } = require('./graphClient');

/**
 * Get chat messages from a specific chat
 * @param {string} chatId - The ID of the chat to retrieve messages from
 * @returns {Promise<Object|null>} Chat messages data or null if failed
 */
async function getChatMessages(chatId) {
  if (!chatId) {
    console.error('Chat ID is required for getChatMessages');
    return null;
  }

  try {
    // Get access token for Graph API
    const accessToken = await getGraphAccessToken();
    if (!accessToken) {
      console.error('Failed to acquire Microsoft Graph API access token');
      return null;
    }

    // Make GET request to Microsoft Graph API
    const response = await axios.get(
      `https://graph.microsoft.com/v1.0/chats/${chatId}/messages`,
      {
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        }
      }
    );

    return response.data;
  } catch (error) {
    console.error('Error getting chat messages:', error.message);
    if (error.response) {
      console.error('Response status:', error.response.status);
      console.error('Response data:', error.response.data);
    }
    return null;
  }
}

/**
 * Send a message to a specific chat
 * @param {string} chatId - The ID of the chat to send message to
 * @param {string} messageContent - The content of the message to send
 * @returns {Promise<Object|null>} Response data or null if failed
 */
async function sendChatMessage(chatId, messageContent) {
  if (!chatId) {
    console.error('Chat ID is required for sendChatMessage');
    return null;
  }

  if (!messageContent) {
    console.error('Message content is required for sendChatMessage');
    return null;
  }

  try {
    // Get access token for Graph API
    const accessToken = await getGraphAccessToken();
    if (!accessToken) {
      console.error('Failed to acquire Microsoft Graph API access token');
      return null;
    }

    // Prepare the request body
    const requestBody = {
      body: {
        content: messageContent
      }
    };

    // Make POST request to Microsoft Graph API
    const response = await axios.post(
      `https://graph.microsoft.com/v1.0/chats/${chatId}/messages`,
      requestBody,
      {
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        }
      }
    );

    return response.data;
  } catch (error) {
    console.error('Error sending chat message:', error.message);
    if (error.response) {
      console.error('Response status:', error.response.status);
      console.error('Response data:', error.response.data);
    }
    return null;
  }
}

// Export both functions
module.exports = {
  getChatMessages,
  sendChatMessage
};
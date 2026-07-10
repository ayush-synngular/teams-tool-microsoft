// Main entry point for the Microsoft Teams tool
require('dotenv').config();

const express = require('express');
const teamsBot = require('./bot/teamsBot');
const App = require('./tabs/App');
const graphClient = require('./graph/graphClient');
const chatOperations = require('./graph/chatOperations');

// Initialize the bot
teamsBot.initialize();

// Initialize the tab application
App.initialize();

// Initialize the Graph API client
graphClient.getGraphAccessToken();

// Create Express app
const app = express();
const port = process.env.PORT || 3000;

// Middleware to parse JSON bodies
app.use(express.json());

// POST route for handling messages
app.post('/api/messages', (req, res) => {
  // Check if adapter is properly configured
  if (!teamsBot.adapter) {
    return res.status(500).json({
      error: 'Bot adapter is not properly configured. Please check your environment variables.'
    });
  }
  
  // Process the request using the CloudAdapter
  teamsBot.adapter.process(req, res, async (context) => {
    // Call the bot's run method to handle the activity
    await teamsBot.run(context);
  });
});

// Start the HTTP server
app.listen(port, () => {
  console.log(`HTTP server listening on port ${port}`);
});

// Export functions for potential use in other modules
module.exports = {
  teamsBot,
  App,
  graphClient,
  chatOperations
};

// For Teams tab, we can also initialize with context if needed
// App.initialize({ context: 'teams-context-data' });

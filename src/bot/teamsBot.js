// Microsoft Teams Bot implementation for Synngular Platform
const readline = require('readline');
const { CloudAdapter, ConfigurationServiceClientCredentialFactory, createBotFrameworkAuthenticationFromConfiguration } = require('botbuilder');

class TeamsBot {
  constructor() {
    this.botName = 'SynngularBot';
    this.version = '1.0.0';
    this.rl = null;
    
    // Read environment variables for authentication
    this.botId = process.env.BOT_ID;
    this.botPassword = process.env.BOT_PASSWORD;
    this.tenantId = process.env.BOT_TENANT_ID;
    this.botType = process.env.BOT_TYPE || 'SingleTenant';
    
    // Validate required environment variables
    if (!this.botId || !this.botPassword || !this.tenantId) {
      console.warn('Warning: BOT_ID, BOT_PASSWORD, and BOT_TENANT_ID environment variables are not set.');
      console.warn('Bot will operate in demonstration mode without authentication.');
    }
    
    // Configure Bot Framework authentication
    try {
      // Create credential factory with environment variables
      this.credentialFactory = new ConfigurationServiceClientCredentialFactory({
        MicrosoftAppId: this.botId,
        MicrosoftAppPassword: this.botPassword,
        MicrosoftAppType: this.botType,
        MicrosoftAppTenantId: this.tenantId
      });
      
      // Create BotFrameworkAuthentication instance
      this.botFrameworkAuthentication = createBotFrameworkAuthenticationFromConfiguration(null, this.credentialFactory);
      
      this.adapter = new CloudAdapter(this.botFrameworkAuthentication);
      
      console.log('Bot Framework authentication configured successfully');
    } catch (error) {
      console.error('Failed to configure Bot Framework authentication:', error.message);
      console.warn('Bot will operate in demonstration mode without authentication.');
    }
  }

  /**
   * Initialize the bot
   */
  initialize() {
    console.log(`Initializing ${this.botName} v${this.version}`);
    
    // Log authentication configuration (without exposing secrets)
    if (this.botId && this.tenantId) {
      console.log(`Authentication configured for tenant: ${this.tenantId.substring(0, 8)}...`);
      console.log(`Bot type: ${this.botType}`);
    } else {
      console.log('No authentication configured - running in demonstration mode');
    }
    
    // Create readline interface for terminal input
    this.rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout
    });

    // Start listening for user input
    this.startListening();
  }

  /**
   * Start listening for user input
   */
  startListening() {
    console.log('Bot is ready. Type your message (or "quit" to exit):');
    
    const askQuestion = () => {
      this.rl.question('> ', (input) => {
        if (input.toLowerCase() === 'quit') {
          console.log('Bot shutting down...');
          this.rl.close();
          return;
        }
        
        // Process the user input like a bot would
        this.processInput(input);
        
        // Continue listening
        askQuestion();
      });
    };
    
    askQuestion();
  }

  /**
   * Process user input like a bot would
   * @param {string} input - The user input
   */
  processInput(input) {
    console.log(`[${this.botName}] Received: "${input}"`);
    
    // Simple bot responses based on input
    if (input.toLowerCase().includes('hello') || input.toLowerCase().includes('hi')) {
      console.log(`[${this.botName}] Response: Hello there! How can I help you today?`);
    } else if (input.toLowerCase().includes('help')) {
      console.log(`[${this.botName}] Response: I'm a basic Teams bot. You can say hello, ask for help, or type 'quit' to exit.`);
    } else if (input.toLowerCase().includes('time')) {
      const now = new Date();
      console.log(`[${this.botName}] Response: The current time is ${now.toLocaleTimeString()}`);
    } else if (input.toLowerCase().includes('date')) {
      const now = new Date();
      console.log(`[${this.botName}] Response: Today's date is ${now.toLocaleDateString()}`);
    } else {
      console.log(`[${this.botName}] Response: Thanks for your message: "${input}". I'm a basic demonstration bot.`);
    }
  }

  /**
   * Send a message to a channel (placeholder for future implementation)
   * @param {string} channelId - The channel ID
   * @param {string} message - The message to send
   */
  sendMessage(channelId, message) {
    console.log(`[${this.botName}] Sending message to channel ${channelId}: ${message}`);
    // Placeholder for actual message sending logic
    return { status: 'sent' };
  }

   /**
    * Get bot information
    * @returns {Object} Bot information
    */
   getInfo() {
     return {
       name: this.botName,
       version: this.version,
       status: 'active'
     };
   }

/**
 * Run the bot with a given context
 * @param {Object} context - The bot context (which is actually the turnContext)
 * @returns {Promise<void>}
 */
async run(context) {
  // Handle the activity using the turn context (context IS the turnContext)
  if (context) {
    try {
      // Get the activity from the context (context IS the turnContext)
      const activity = context.activity;
      
      // Process the activity - simple echo response for demonstration
      if (activity.type === 'message' && activity.text) {
        // Echo the received message back to the user
        await context.sendActivity(`[${this.botName}] Received: "${activity.text}"`);
      } else {
        // Send a welcome message for other activity types
        await context.sendActivity(`[${this.botName}] Activity received (type: ${activity.type})`);
      }
    } catch (error) {
      console.error('Error processing bot activity:', error);
    }
  } else {
    console.warn('Invalid context provided to run method');
  }
}
 }

// Create and export a singleton instance
const teamsBot = new TeamsBot();
module.exports = teamsBot;

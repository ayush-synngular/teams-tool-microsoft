# Synngular Platform Teams Integration

Microsoft Teams integration tool for the Synngular Platform.

## Overview

This project provides a Microsoft Teams integration that allows users to interact with the Synngular Platform directly from Teams. It includes a bot for messaging capabilities and a tab application for rich UI experiences.

## Project Structure

```
.
├── tool.json                 # Tool metadata
├── appPackage/               # Teams app package
│   └── manifest.json         # Teams app manifest
├── src/                      # Source code
│   ├── index.js              # Main entry point
│   ├── bot/                  # Bot functionality
│   │   └── teamsBot.js       # Teams bot implementation
│   └── tabs/                 # Tab application
│       └── App.js            # Tab application implementation
├── package.json              # Project dependencies and scripts
├── .env                      # Environment variables (not committed)
├── .env.example              # Example environment variables
├── .gitignore                # Git ignore patterns
└── README.md                 # This file
```

## Getting Started

### Prerequisites

- Node.js (version 16 or higher)
- npm or yarn

### Installation

1. Clone the repository
2. Install dependencies:
   ```bash
   npm install
   ```

### Configuration

1. Copy `.env.example` to `.env`:
   ```bash
   cp .env.example .env
   ```
2. Update the `.env` file with your actual configuration values

### Running the Application

Development mode:
```bash
npm run dev
```

Production mode:
```bash
npm start
```

## Scripts

- `npm start` - Start the application
- `npm run dev` - Start in development mode with auto-restart
- `npm test` - Run tests

## License

This project is licensed under the MIT License.
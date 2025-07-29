# Rabt-signature
# Office Add-in Web Development Setup

## Overview
This document summarizes the changes made to configure the Office Add-in project to run on Outlook Web instead of Outlook Desktop.

## Problem Statement
The original project was configured to launch Outlook Desktop when running `npm start`, but the user wanted to:
1. Run the local web server
2. Open Outlook in the browser instead of desktop
3. Test the add-in in Outlook Web

## Changes Made

### 1. Updated package.json Configuration

**Before:**
```json
"config": {
  "app_to_debug": "outlook",
  "app_type_to_debug": "desktop",
  "dev_server_port": 4000
}
```

**After:**
```json
"config": {
  "app_to_debug": "outlook",
  "app_type_to_debug": "web",
  "dev_server_port": 4001
}
```

### 2. Updated npm Scripts

**Before:**
```json
"start": "office-addin-debugging start manifest.xml"
```

**After:**
```json
"start": "start https://outlook.office.com",
"start-dev": "npm run dev-server"
```

### 3. Updated webpack.config.js

**Changes made:**
- Changed `urlDev` from `"https://localhost:4000/"` to `"https://localhost:4001/"`
- Updated fallback port from `4000` to `4001`

### 4. Updated manifest.xml

**Changes made:**
- Updated all localhost URLs from port 4000 to port 4001:
  - IconUrl: `https://localhost:4001/assets/icon-64.png`
  - HighResolutionIconUrl: `https://localhost:4001/assets/icon-128.png`
  - DesktopSettings SourceLocation: `https://localhost:4001/taskpane.html`
  - Commands.Url: `https://localhost:4001/commands.html`
  - Taskpane.Url: `https://localhost:4001/taskpane.html`
  - All icon resources updated to use port 4001

### 5. Added VS Code Task for Web Debugging

Added a new task in `.vscode/tasks.json`:
```json
{
  "label": "Debug: Outlook Web",
  "type": "shell",
  "command": "npm",
  "args": [
    "run",
    "start",
    "--",
    "web",
    "--app",
    "outlook"
  ],
  "presentation": {
    "clear": true,
    "panel": "dedicated"
  },
  "problemMatcher": []
}
```

## How to Use

### Development Workflow

1. **Start the development server:**
   ```bash
   npm run start-dev
   ```
   or
   ```bash
   npm run dev-server
   ```

2. **Open Outlook Web:**
   ```bash
   npm start
   ```
   This will open https://outlook.office.com in your default browser.

3. **Manual Sideloading:**
   - In Outlook Web, you need to manually sideload the add-in
   - Use the manifest.xml file for sideloading
   - The development server will be running at https://localhost:4001/

### Available Scripts

- `npm start` - Opens Outlook Web in browser
- `npm run start-dev` - Starts the development server
- `npm run dev-server` - Starts the webpack development server
- `npm run build` - Builds for production
- `npm run build:dev` - Builds for development
- `npm run validate` - Validates the manifest.xml
- `npm run watch` - Builds and watches for changes

## Troubleshooting

### Port Conflicts
If you encounter port 4001 already in use:
1. Check if the dev server is already running
2. Stop any existing servers
3. Or change the port in package.json `dev_server_port` config

### Manifest Validation
The manifest has been validated and supports:
- Outlook 2013 or later on Windows
- Outlook 2016 or later on Windows  
- Outlook 2019 or later on Windows
- Outlook 2013 or later on Mac
- Outlook 2016 or later on Mac
- Outlook 2019 or later on Mac
- **Outlook on the web** ✓
- Outlook on Windows (Microsoft 365)
- Outlook on Mac (Microsoft 365)

### Web vs Desktop Limitations
- The office-addin-debugging tool doesn't support automatic sideloading to Outlook Web
- Manual sideloading is required for web testing
- The same manifest works for both desktop and web platforms

## Technical Details

### URL Structure
- **Development server:** https://localhost:4001/
- **Taskpane:** https://localhost:4001/taskpane.html
- **Commands:** https://localhost:4001/commands.html
- **Assets:** https://localhost:4001/assets/

### Security Considerations
- HTTPS certificates are automatically managed by office-addin-dev-certs
- Localhost loopback exemptions may need to be configured for Edge browser
- The development server includes CORS headers for cross-origin requests

## Files Modified

1. **package.json** - Updated configuration and scripts
2. **webpack.config.js** - Updated development URLs and ports
3. **manifest.xml** - Updated all localhost URLs to use port 4001
4. **.vscode/tasks.json** - Added web debugging task

## Next Steps

1. Run `npm run start-dev` to start the development server
2. Run `npm start` to open Outlook Web
3. Manually sideload the add-in using the manifest.xml file
4. Test your add-in functionality in Outlook Web

The project is now fully configured for web development and testing in Outlook Web!

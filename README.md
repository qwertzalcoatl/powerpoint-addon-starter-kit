# ISTA PowerPoint Add-in

A modern PowerPoint add-in built with React and Fluent UI that displays "Hello, world!" and provides extensible functionality.

## Features

- Built with React 18 and TypeScript
- Uses Fluent UI React v9 for Microsoft-native design
- Supports PowerPoint on Windows, Mac, and web
- Webpack-based build system
- Hot module replacement for development

## Getting Started

### Prerequisites

- Node.js (latest LTS version)
- PowerPoint (part of Microsoft 365)

### Installation

1. Clone this repository
2. Install dependencies:
   ```bash
   npm install
   ```

### Development

1. Start the development server:
   ```bash
   npm run dev-server
   ```

2. In another terminal, start the add-in:
   ```bash
   npm start
   ```

3. The add-in will open in PowerPoint with a "Show Taskpane" button in the Home tab

### Building

To build for production:
```bash
npm run build
```

### Validation

To validate the manifest:
```bash
npm run validate
```

## Project Structure

```
src/
├── taskpane/
│   ├── components/
│   │   └── App.tsx          # Main React component
│   ├── taskpane.html        # HTML template
│   └── taskpane.ts          # Entry point
├── manifest.xml             # Add-in manifest
└── webpack.config.js        # Build configuration
```

## Extending the Add-in

This add-in is designed to be extensible. You can:

1. Add new React components in `src/taskpane/components/`
2. Implement Office.js APIs for PowerPoint integration
3. Add new UI elements using Fluent UI components
4. Extend functionality through the manifest.xml

## Office.js APIs

The add-in uses Office.js APIs for PowerPoint integration. Key capabilities include:

- Reading and writing to slides
- Inserting content (text, images, shapes)
- Accessing presentation properties
- Responding to events

## License

This project is licensed under the MIT License.
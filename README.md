# Planning App

Single-page planning tool with a built-in skill matrix, light/dark theme switch, and minimal Node-based persistence.

## What’s inside
- `index.html`, `style.css`, `app.js`: front-end UI and logic (planning grid, matrix, light/dark toggle).
- `server.js`: tiny HTTP server (no dependencies) serving static files and saving state to disk.
- `planning-state.json`: current saved state. `planning-backups.json`: rolling backups.
- `icons/`, `avatars/`: asset folders.

## Run locally
Requirements: Node.js 16+.

```sh
node server.js
```

Then open http://127.0.0.1:3001 in a browser. State is written next to the app; stop/start the server and your data stays.

## Common tasks
- Toggle theme: Use the “Light” switch under **Actions** in the left toolbar.
- Show skill matrix: use the circular switch at the bottom center to flip the sheet.
- Backups: “Backup now” / “Restore selected” buttons in the UI, stored in `planning-backups.json`.

## Deploying
Any static host works; add a lightweight API/edge function to read/write `planning-state.json` if you need persistence beyond local disk.

## Licensing
Not specified; add a license if you plan to share publicly.

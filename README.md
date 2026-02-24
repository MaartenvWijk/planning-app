# Planning App

Single-page planning tool based on stations with a built-in skill matrix, and minimal Node-based persistence. It tracks which person worked at what station on a shift.

## What’s inside
- `index.html`, `style.css`, `app.js`: front-end UI and logic (planning grid, matrix).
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
- Add people, stations, shifts and groups
- Show skill matrix: use the circular switch at the bottom center to flip the sheet.
- Backups: “Backup now” / “Restore selected” buttons in the UI, stored in `planning-backups.json`.

## Deploying
Any static host works; add a lightweight API/edge function to read/write `planning-state.json` if you need persistence beyond local disk.

## Licensing
MIT License.

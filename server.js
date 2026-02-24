// Minimal local persistence server (no dependencies beyond Node built-ins)
// Usage: node server.js
// Stores state in planning-state.json in the same folder.

const http = require("http");
const fs = require("fs");
const path = require("path");

const PORT = process.env.PORT || 3001;
const HOST = "127.0.0.1";
const FILE = path.join(__dirname, "planning-state.json");
const BACKUP_FILE = path.join(__dirname, "planning-backups.json");
const PUBLIC = new Set(["/", "/index.html", "/app.js", "/style.css", "/icons/manifest.json"]);
const ICONS_DIR = path.join(__dirname, "icons");
const AVATARS_DIR = path.join(__dirname, "avatars");

function log(...args) {
  console.log(new Date().toISOString(), ...args);
}

function readState() {
  try {
    const txt = fs.readFileSync(FILE, "utf8");
    return JSON.parse(txt);
  } catch {
    return null;
  }
}

function writeState(obj) {
  fs.writeFileSync(FILE, JSON.stringify(obj, null, 2), "utf8");
}

function readBackups() {
  try {
    const txt = fs.readFileSync(BACKUP_FILE, "utf8");
    const arr = JSON.parse(txt);
    return Array.isArray(arr) ? arr : [];
  } catch {
    return [];
  }
}

function writeBackups(arr) {
  fs.writeFileSync(BACKUP_FILE, JSON.stringify(arr, null, 2), "utf8");
}

const server = http.createServer((req, res) => {
  const cleanUrl = req.url.split("?")[0];
  log(req.method, req.url);
  // Static files (root + manifest)
  if (req.method === "GET" && PUBLIC.has(cleanUrl)) {
    const filePath = path.join(__dirname, req.url === "/" ? "index.html" : cleanUrl.slice(1));
    const ext = path.extname(filePath).toLowerCase();
    const type = ext === ".html" ? "text/html"
      : ext === ".js" ? "application/javascript"
      : ext === ".css" ? "text/css"
      : ext === ".json" ? "application/json"
      : "text/plain";
    try {
      const data = fs.readFileSync(filePath);
      res.writeHead(200, { "Content-Type": type });
      return res.end(data);
    } catch {
      res.writeHead(404);
      return res.end();
    }
  }

  // Icons folder
  if (req.method === "GET" && req.url.startsWith("/icons/")) {
    const rel = req.url.replace(/^\/+/, "").split("?")[0];
    const filePath = path.join(ICONS_DIR, rel.replace(/^icons[\\/]/, ""));
    const normalized = path.normalize(filePath);
    if (!normalized.startsWith(ICONS_DIR)) {
      res.writeHead(403);
      return res.end();
    }
    const ext = path.extname(normalized).toLowerCase();
    const type = ext === ".png" ? "image/png"
      : ext === ".jpg" || ext === ".jpeg" ? "image/jpeg"
      : ext === ".svg" ? "image/svg+xml"
      : "application/octet-stream";
    try {
      const data = fs.readFileSync(normalized);
      res.writeHead(200, { "Content-Type": type });
      return res.end(data);
    } catch {
      res.writeHead(404);
      return res.end();
    }
  }

  // Avatars folder + manifest
  if (req.method === "GET" && cleanUrl === "/avatars/manifest.json") {
    try {
      const files = fs.readdirSync(AVATARS_DIR)
          .filter(f => /\.(png|jpe?g|svg)$/i.test(f))
          .sort();
      res.writeHead(200, { "Content-Type": "application/json" });
      return res.end(JSON.stringify(files));
    } catch (err) {
      res.writeHead(404, { "Content-Type": "application/json" });
      return res.end(JSON.stringify({ ok: false, error: err.message }));
    }
  }

  if (req.method === "GET" && req.url.startsWith("/avatars/")) {
    const rel = req.url.replace(/^\/+/, "").split("?")[0];
    const filePath = path.join(AVATARS_DIR, rel.replace(/^avatars[\\/]/, ""));
    const normalized = path.normalize(filePath);
    if (!normalized.startsWith(AVATARS_DIR)) {
      res.writeHead(403);
      return res.end();
    }
    const ext = path.extname(normalized).toLowerCase();
    const type = ext === ".png" ? "image/png"
      : ext === ".jpg" || ext === ".jpeg" ? "image/jpeg"
      : ext === ".svg" ? "image/svg+xml"
      : "application/octet-stream";
    try {
      const data = fs.readFileSync(normalized);
      res.writeHead(200, { "Content-Type": type });
      return res.end(data);
    } catch {
      res.writeHead(404);
      return res.end();
    }
  }

  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET,POST,OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");
  if (req.method === "OPTIONS") {
    res.writeHead(204);
    return res.end();
  }

  if (req.method === "GET" && req.url === "/state") {
    const state = readState();
    if (state === null) {
      log("GET /state -> missing file", FILE);
      res.writeHead(404, { "Content-Type": "application/json" });
      return res.end(JSON.stringify({ ok: false, error: "missing", file: FILE }));
    }
    log("GET /state -> ok");
    res.writeHead(200, { "Content-Type": "application/json" });
    return res.end(state ? JSON.stringify(state) : "{}");
  }

  if (req.method === "POST" && req.url === "/state") {
    let body = "";
    req.on("data", chunk => (body += chunk));
    req.on("end", () => {
      try {
        const parsed = JSON.parse(body || "{}");
        writeState(parsed);
      log("POST /state -> wrote", FILE, "bytes", body.length);
      res.writeHead(200, { "Content-Type": "application/json" });
      res.end(JSON.stringify({ ok: true }));
    } catch (err) {
      log("POST /state error", err.message);
        res.writeHead(400, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ ok: false, error: err.message }));
      }
    });
    return;
  }

  if (req.method === "POST" && req.url === "/reset") {
    try {
      fs.unlinkSync(FILE);
      log("POST /reset -> removed", FILE);
    } catch (err) {
      if (err.code !== "ENOENT") {
        log("POST /reset error", err.message);
        res.writeHead(500, { "Content-Type": "application/json" });
        return res.end(JSON.stringify({ ok: false, error: err.message }));
      }
      log("POST /reset -> file already missing", FILE);
    }
    res.writeHead(200, { "Content-Type": "application/json" });
    return res.end(JSON.stringify({ ok: true }));
  }

  if (req.method === "POST" && req.url === "/backup") {
    let body = "";
    req.on("data", chunk => (body += chunk));
    req.on("end", () => {
      try {
        const parsed = JSON.parse(body || "{}");
        if (!parsed?.data) throw new Error("missing data");
        const entry = {
          ts: parsed.ts || new Date().toISOString(),
          reason: parsed.reason || "remote",
          data: parsed.data
        };
        const existing = readBackups();
        existing.push(entry);
        const limited = existing.slice(-50);
        writeBackups(limited);
        log("POST /backup -> stored", BACKUP_FILE, "total", limited.length);
        res.writeHead(200, { "Content-Type": "application/json" });
        return res.end(JSON.stringify({ ok: true }));
      } catch (err) {
        log("POST /backup error", err.message);
        res.writeHead(400, { "Content-Type": "application/json" });
        return res.end(JSON.stringify({ ok: false, error: err.message }));
      }
    });
    return;
  }

  if (req.method === "GET" && req.url === "/backup") {
    const arr = readBackups();
    res.writeHead(200, { "Content-Type": "application/json" });
    return res.end(JSON.stringify({ ok: true, backups: arr }));
  }

  res.writeHead(404);
  res.end();
});

server.listen(PORT, HOST, () => {
  log(`Planning persistence server running on http://${HOST}:${PORT}`);
  log(`Data file: ${FILE}`);
});

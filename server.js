"use strict";

const https = require("node:https");
const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");

const root = __dirname;
const allowedFiles = new Map([
  ["/", ["taskpane.html", "text/html; charset=utf-8"]],
  ["/taskpane.html", ["taskpane.html", "text/html; charset=utf-8"]],
  ["/taskpane.css", ["taskpane.css", "text/css; charset=utf-8"]],
  ["/message-link.js", ["message-link.js", "text/javascript; charset=utf-8"]],
  ["/taskpane.js", ["taskpane.js", "text/javascript; charset=utf-8"]],
  ["/manifest.xml", ["manifest.xml", "application/xml; charset=utf-8"]]
]);
for (const size of [16, 32, 64, 80, 128]) {
  allowedFiles.set(`/assets/icon-${size}.png`, [path.join("assets", `icon-${size}.png`), "image/png"]);
}

const result = spawnSync("pwsh", [
  "-NoLogo", "-NoProfile", "-NonInteractive", "-File",
  path.join(root, "scripts", "localhost-certificate.ps1")
], { encoding: "utf8", windowsHide: true });
if (result.error || result.status !== 0) {
  console.error("Could not create an in-memory HTTPS certificate. Install PowerShell 7 (pwsh).");
  if (result.error) console.error(result.error.message);
  if (result.stderr) console.error(result.stderr.trim());
  process.exit(1);
}
const credentials = JSON.parse(result.stdout.replace(/^\uFEFF/, ""));
const certificatePath = path.join(root, "localhost.cer");

const server = https.createServer(credentials, (request, response) => {
  if (request.headers.host !== "localhost:3000") {
    response.writeHead(400).end("Use https://localhost:3000");
    return;
  }
  if (request.method !== "GET" && request.method !== "HEAD") {
    response.writeHead(405, { Allow: "GET, HEAD" }).end();
    return;
  }
  const pathname = new URL(request.url, "https://localhost:3000").pathname;
  const asset = allowedFiles.get(pathname);
  if (!asset) {
    response.writeHead(404).end("Not found");
    return;
  }
  fs.readFile(path.join(root, asset[0]), (error, contents) => {
    if (error) {
      console.error(`Cannot serve ${asset[0]}: ${error.message}`);
      response.writeHead(500).end("Could not read add-in file. Run npm run build.");
      return;
    }
    response.writeHead(200, {
      "Content-Type": asset[1],
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
      "Referrer-Policy": "no-referrer",
      "Permissions-Policy": "clipboard-write=(self)"
    });
    response.end(request.method === "HEAD" ? undefined : contents);
  });
});
server.on("error", (error) => {
  console.error(`HTTPS server failed: ${error.message}`);
  process.exitCode = 1;
});
server.listen(3000, "127.0.0.1", () => {
  // Only the PUBLIC certificate is written. TLS keys are never written to disk.
  fs.writeFileSync(certificatePath, credentials.cert);
  console.log("Message Link is running at https://localhost:3000");
  console.log("Public development certificate: " + certificatePath);
  console.log("Trust this certificate as described in README.md, then sideload manifest.xml.");
  console.log("A new certificate is generated on each start. Keep this process running while using the add-in.");
});

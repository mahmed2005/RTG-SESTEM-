const { createReadStream, existsSync, statSync } = require("node:fs");
const { createServer } = require("node:http");
const path = require("node:path");

const distDir = path.join(__dirname, "dist");
const indexFile = path.join(distDir, "index.html");
const port = Number(process.env.PORT || 3000);
const mimeTypes = {
  ".css": "text/css; charset=utf-8",
  ".gif": "image/gif",
  ".html": "text/html; charset=utf-8",
  ".ico": "image/x-icon",
  ".jpeg": "image/jpeg",
  ".jpg": "image/jpeg",
  ".js": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".webp": "image/webp",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
};

if (!existsSync(indexFile)) {
  console.error("RTG System build is missing. Run the production build first.");
  process.exit(1);
}

const server = createServer((request, response) => {
  if (request.method !== "GET" && request.method !== "HEAD") {
    response.writeHead(405, { Allow: "GET, HEAD" });
    response.end();
    return;
  }

  let pathname;
  try {
    pathname = decodeURIComponent(new URL(request.url || "/", "http://localhost").pathname);
  } catch {
    response.writeHead(400);
    response.end("Bad request");
    return;
  }

  const requestedFile = path.resolve(distDir, `.${pathname}`);
  const isInsideDist = requestedFile === distDir || requestedFile.startsWith(`${distDir}${path.sep}`);
  const file = isInsideDist && existsSync(requestedFile) && statSync(requestedFile).isFile()
    ? requestedFile
    : indexFile;
  const contentType = mimeTypes[path.extname(file).toLowerCase()] || "application/octet-stream";

  response.writeHead(200, {
    "Content-Type": contentType,
    "Cache-Control": file === indexFile ? "no-cache" : "public, max-age=3600",
    "X-Content-Type-Options": "nosniff",
  });

  if (request.method === "HEAD") {
    response.end();
    return;
  }

  createReadStream(file).pipe(response);
});

server.listen(port, "127.0.0.1", () => {
  console.log(`RTG System is running at http://127.0.0.1:${port}/`);
});

server.on("error", (error) => {
  console.error(`Could not start RTG System on port ${port}: ${error.message}`);
  process.exit(1);
});

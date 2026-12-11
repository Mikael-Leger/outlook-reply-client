import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import https from "node:https";
import { homedir } from "node:os";
import { dirname, extname, join, normalize, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import selfsigned from "selfsigned";

const __dirname = dirname(fileURLToPath(import.meta.url));
const rootDir = resolve(__dirname, "..");
const port = Number(process.env.PORT || 3000);

const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".mjs": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".xml": "application/xml; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon",
};

function loadOrCreateCerts() {
  // 1. Prefer Microsoft's trusted office-addin-dev-certs if installed via `npm run cert`
  const officeCertDir = join(homedir(), ".office-addin-dev-certs");
  const officeCert = join(officeCertDir, "localhost.crt");
  const officeKey = join(officeCertDir, "localhost.key");
  if (existsSync(officeCert) && existsSync(officeKey)) {
    console.log("Certificat TLS : ~/.office-addin-dev-certs/localhost.crt");
    return {
      cert: readFileSync(officeCert),
      key: readFileSync(officeKey),
      trusted: true,
    };
  }

  // 2. Fallback to local self-signed cert in .certs/
  const localCertDir = join(rootDir, ".certs");
  const localCert = join(localCertDir, "localhost.crt");
  const localKey = join(localCertDir, "localhost.key");
  if (!existsSync(localCert) || !existsSync(localKey)) {
    mkdirSync(localCertDir, { recursive: true });
    const pems = selfsigned.generate(
      [{ name: "commonName", value: "localhost" }],
      {
        days: 365,
        keySize: 2048,
        algorithm: "sha256",
        extensions: [
          {
            name: "subjectAltName",
            altNames: [
              { type: 2, value: "localhost" },
              { type: 7, ip: "127.0.0.1" },
            ],
          },
        ],
      },
    );
    writeFileSync(localCert, pems.cert, "utf8");
    writeFileSync(localKey, pems.private, "utf8");
    console.log("Certificat auto-signé généré dans .certs/");
  } else {
    console.log("Certificat TLS : .certs/localhost.crt (auto-signé)");
  }

  return {
    cert: readFileSync(localCert),
    key: readFileSync(localKey),
    trusted: false,
  };
}

const { cert, key, trusted } = loadOrCreateCerts();

const server = https.createServer({ cert, key }, (req, res) => {
  const urlPath = new URL(req.url || "/", `https://localhost:${port}`).pathname;
  const relPath = urlPath === "/" ? "index.html" : urlPath.replace(/^\/+/, "");
  const safePath = normalize(relPath).replace(/^(\.\.(\/|\\|$))+/, "");
  const fullPath = resolve(rootDir, safePath);

  if (!fullPath.startsWith(rootDir) || !existsSync(fullPath) || !statSync(fullPath).isFile()) {
    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("404 Not Found");
    return;
  }

  const ext = extname(fullPath).toLowerCase();
  res.writeHead(200, {
    "Content-Type": MIME_TYPES[ext] || "application/octet-stream",
    "Cache-Control": "no-store",
    "Access-Control-Allow-Origin": "*",
  });
  res.end(readFileSync(fullPath));
});

server.listen(port, "127.0.0.1", () => {
  console.log(`\nExtension Outlook servie sur https://localhost:${port}`);
  if (!trusted) {
    console.log(
      "Note : ouvre https://localhost:" +
        port +
        " dans ton navigateur et accepte le certificat local (ou lance `npm run cert` pour un certificat approuvé par le système).",
    );
  }
  console.log("Sideload Outlook : https://aka.ms/olksideload → Mes compléments → Ajouter à partir d'un fichier → manifest.xml\n");
});

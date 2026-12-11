import { readFileSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const manifestPath = resolve(__dirname, "..", "manifest.xml");

const rawUrl = process.argv[2];
if (!rawUrl) {
  console.error("Usage: node scripts/set-url.mjs <https-base-url>");
  console.error("Exemple: node scripts/set-url.mjs https://mikael-leger.github.io/outlook-reply-client");
  process.exit(1);
}

const parsed = new URL(rawUrl);
if (parsed.protocol !== "https:") {
  console.error("Erreur : Outlook exige une URL en https://");
  process.exit(1);
}

const baseUrl = rawUrl.replace(/\/+$/, "");
const origin = parsed.origin;

let xml = readFileSync(manifestPath, "utf8");

// Replace AppDomain with pure origin (scheme + host + optional port)
xml = xml.replace(
  /<AppDomain>https:\/\/[^<]+<\/AppDomain>/g,
  `<AppDomain>${origin}</AppDomain>`,
);

// Replace all asset / html / support URLs
xml = xml.replace(
  /(DefaultValue=")https:\/\/[^"]+?(\/(?:assets\/icon-\d+\.png|commands\.html)?)"/g,
  `$1${baseUrl}$2"`,
);

writeFileSync(manifestPath, xml, "utf8");
console.log(`manifest.xml mis à jour → ${baseUrl} (AppDomain: ${origin})`);

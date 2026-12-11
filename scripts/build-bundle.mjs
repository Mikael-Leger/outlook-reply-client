import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const rootDir = resolve(__dirname, "..");
const distDir = join(rootDir, "dist");
mkdirSync(distDir, { recursive: true });

function stripModuleSyntax(code) {
  return code
    .replace(/^\s*import\s+[\s\S]*?from\s+["'][^"']+["'];?\s*$/gm, "")
    .replace(/^\s*export\s+(?=(?:async\s+)?(?:function|const|let|var|class)\b)/gm, "");
}

const configSrc = stripModuleSyntax(readFileSync(join(rootDir, "src", "config.js"), "utf8"));
const parserSrc = stripModuleSyntax(readFileSync(join(rootDir, "src", "parser.js"), "utf8"));
const commandsSrc = stripModuleSyntax(readFileSync(join(rootDir, "src", "commands.js"), "utf8"));

const bundle = `/* Auto-generated classic script bundle for Outlook FunctionFile (no type="module"). */
(function () {
  "use strict";

${configSrc}

${parserSrc}

${commandsSrc}
})();
`;

const outPath = join(distDir, "commands.bundle.js");
writeFileSync(outPath, bundle, "utf8");
console.log(`Built ${outPath} (${bundle.length} bytes)`);

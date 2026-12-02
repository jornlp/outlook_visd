import { copyFile, cp, mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { build } from "esbuild";

const [configFile = "config.json", outputDir = "dist"] = process.argv.slice(2);
const defaults = JSON.parse(await readFile("config.example.json", "utf8"));
let overrides = {};
try {
  overrides = JSON.parse(await readFile(configFile, "utf8"));
} catch (error) {
  if (error.code !== "ENOENT" || process.argv[2]) throw error;
}
const config = { ...defaults, ...overrides };

const uuid = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const address = new URL(overrides.baseUrl ?? overrides.origin ?? defaults.baseUrl);
if (address.protocol !== "https:" || address.username || address.password || address.search || address.hash) {
  throw new Error("Set baseUrl to the HTTPS URL that will host the add-in, including any project path.");
}
const baseUrl = address.origin + address.pathname.replace(/\/+$/, "");
if (config.clientId && !uuid.test(config.clientId)) {
  throw new Error("Set clientId to the Microsoft Entra application (client) ID.");
}
if (config.tenantId !== "organizations" && !uuid.test(config.tenantId)) {
  throw new Error('Set tenantId to the directory (tenant) ID or "organizations".');
}
if (address.hostname !== "localhost" && !config.clientId) {
  throw new Error("Set clientId before building for deployment.");
}

await mkdir(join(outputDir, ".well-known"), { recursive: true });
await cp("public", outputDir, { recursive: true });
await build({
  entryPoints: ["src/pane.js", "src/reply.js"],
  bundle: true,
  format: "iife",
  outdir: outputDir,
  target: "safari16",
  minify: true,
  define: {
    VISD_CONFIG: JSON.stringify({ clientId: config.clientId, tenantId: config.tenantId }),
  },
});

const template = await readFile("manifest.xml", "utf8");
const manifestBaseUrl = baseUrl.replaceAll("&", "&amp;");
await writeFile(join(outputDir, "manifest.xml"), template.replaceAll("https://localhost:3000", () => manifestBaseUrl));
await writeFile(join(outputDir, ".well-known/microsoft-officeaddins-allowed.json"), JSON.stringify({
  allowed: [baseUrl + "/reply.js"],
}, null, 2) + "\n");
await writeFile(join(outputDir, ".nojekyll"), "");
await copyFile(join(outputDir, "pane.html"), join(outputDir, "index.html"));

console.log("Built Outlook add-in at " + baseUrl);
if (!config.clientId) console.log("Set clientId in " + configFile + " to enable Microsoft 365 connection.");

import { readFile } from "node:fs/promises";
import { createServer } from "node:https";

const routes = new Map([
  ["/", ["pane.html", "text/html"]],
  ["/pane.html", ["pane.html", "text/html"]],
  ["/pane.js", ["pane.js", "text/javascript"]],
  ["/pane.css", ["pane.css", "text/css"]],
  ["/runtime.html", ["runtime.html", "text/html"]],
  ["/reply.js", ["reply.js", "text/javascript"]],
  ["/manifest.xml", ["manifest.xml", "application/xml"]],
  ["/.well-known/microsoft-officeaddins-allowed.json",
    [".well-known/microsoft-officeaddins-allowed.json", "application/json"]],
]);
for (const size of [16, 32, 64, 80, 128]) {
  const name = "icon-" + size + ".png";
  routes.set("/" + name, [name, "image/png"]);
}
const port = Number(process.env.VISD_PORT || 3000);
const key = await readFile(process.env.VISD_TLS_KEY || ".local/localhost-key.pem");
const cert = await readFile(process.env.VISD_TLS_CERT || ".local/localhost.pem");

createServer({ key, cert }, async (request, response) => {
  const route = routes.get(request.url.split("?")[0]);
  if (!route || !["GET", "HEAD"].includes(request.method)) {
    response.writeHead(404).end();
    return;
  }
  const [file, type] = route;
  try {
    const data = await readFile("dist/" + file);
    response.writeHead(200, {
      "Content-Type": type,
      "Content-Length": data.length,
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    }).end(request.method === "HEAD" ? undefined : data);
  } catch {
    response.writeHead(404).end();
  }
}).listen(port, "localhost", () => console.log("VISD Signature is available at https://localhost:" + port));

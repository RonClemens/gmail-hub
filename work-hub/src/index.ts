import { createServer } from "node:http";
import { timingSafeEqual } from "node:crypto";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { type Config, ConfigError, describe, loadConfig } from "./config.js";
import { buildProviders } from "./providers.js";
import { registerWorkTools } from "./tools.js";

// Everything goes to stderr: with the stdio transport, stdout carries the MCP protocol.
const log = (...a: unknown[]) => console.error(...a);

function load(): Config {
  try {
    return loadConfig(process.env);
  } catch (e) {
    log(e instanceof ConfigError ? e.message : e);
    process.exit(1);
  }
}
const cfg = load();
const deps = {
  ...buildProviders(cfg),
  outlookWrites: cfg.outlook?.writes,
  outlookSend: cfg.outlook?.send,
  adoWrites: cfg.ado?.writes,
};
const makeServer = () => {
  const s = new McpServer({ name: "work-hub", version: "0.1.0" });
  registerWorkTools(s, deps);
  return s;
};

if (cfg.transport === "stdio") {
  await makeServer().connect(new StdioServerTransport());
  log(describe(cfg));
} else {
  const { host, port, secret } = cfg.http!;
  const path = `/${secret}/mcp`;
  const same = (a: string, b: string) => {
    const x = Buffer.from(a);
    const y = Buffer.from(b);
    return x.length === y.length && timingSafeEqual(x, y);
  };
  createServer(async (req, res) => {
    const url = (req.url ?? "").split("?")[0];
    if (url === "/healthz") return void res.end("ok");
    if (!same(url, path)) return void res.writeHead(404).end();
    if (req.method !== "POST") return void res.writeHead(405, { Allow: "POST" }).end();
    const chunks: Buffer[] = [];
    let size = 0;
    for await (const c of req) {
      size += (c as Buffer).length;
      if (size > 1_000_000) return void res.writeHead(413).end();
      chunks.push(c as Buffer);
    }
    let body: unknown;
    try {
      body = JSON.parse(Buffer.concat(chunks).toString("utf8"));
    } catch {
      return void res.writeHead(400).end();
    }
    const server = makeServer();
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined });
    res.on("close", () => {
      transport.close();
      server.close();
    });
    try {
      await server.connect(transport);
      await transport.handleRequest(req, res, body);
    } catch (e) {
      log("mcp error", e instanceof Error ? e.message : e);
      if (!res.headersSent) res.writeHead(500).end();
    }
  }).listen(port, host, () => log(`${describe(cfg)}; listening on ${host}:${port}`));
}

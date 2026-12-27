import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { Account, Clients } from "./accounts.js";
import { Nextcloud, NextcloudStore } from "./nextcloud.js";
import { registerStoreTools } from "./storeTools.js";

export { safeName, withSuffix } from "./storeTools.js";

/** nc_* filing tools on a Nextcloud server. */
export function registerNextcloudTools(server: McpServer, nc: Nextcloud, accounts: Account[], make: (a: Account) => Clients) {
  registerStoreTools(server, new NextcloudStore(nc), "nc", accounts, make);
}

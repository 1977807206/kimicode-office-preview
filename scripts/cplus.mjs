#!/usr/bin/env node
// KimiCode+ 本地插件安装/管理小工具
// 用法:
//   node scripts/cplus.mjs api <METHOD> <PATH> [JSON_BODY]
//   node scripts/cplus.mjs install <pluginDir>
//   node scripts/cplus.mjs enable <id> | disable <id> | uninstall <id>
import { readFileSync } from "node:fs";
import { join } from "node:path";

const runtimePath = join(process.env.APPDATA || "", "EnhancedKimiDesktop", "runtime.json");
const runtime = JSON.parse(readFileSync(runtimePath, "utf8"));
const base = runtime.gatewayUrl.replace(/\/v1$/, "");
const token = runtime.pairingToken;

async function api(method, path, body) {
  const res = await fetch(base + "/enhance/v1" + path, {
    method,
    headers: {
      Authorization: "Bearer " + token,
      ...(body !== undefined ? { "Content-Type": "application/json" } : {}),
    },
    body: body !== undefined ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let data;
  try { data = text ? JSON.parse(text) : null; } catch { data = text; }
  if (!res.ok) {
    const err = new Error(`${method} ${path} -> HTTP ${res.status}: ${text}`);
    err.status = res.status;
    err.data = data;
    throw err;
  }
  return data;
}

const [cmd, ...args] = process.argv.slice(2);
if (cmd === "api") {
  const [method, path, body] = args;
  console.log(JSON.stringify(await api(method, path, body ? JSON.parse(body) : undefined), null, 2));
} else if (cmd === "install") {
  const root = args[0];
  const preview = await api("POST", "/plugins/preview", { root });
  console.log("preview:", JSON.stringify(preview, null, 2));
  if (!preview.compatible) throw new Error("plugin not compatible with this host");
  const install = await api("POST", "/plugins/install", {
    root,
    packageDigest: preview.packageDigest,
    capabilities: preview.capabilities,
    confirmPrivileged: true,
  });
  console.log("installed:", JSON.stringify({ id: install.id, version: install.version, state: install.state, enabled: install.enabled }, null, 2));
  const enabled = await api("POST", `/plugins/${encodeURIComponent(preview.id)}/enable`, {});
  console.log("enabled:", JSON.stringify({ id: enabled.id, state: enabled.state, enabled: enabled.enabled }, null, 2));
} else if (cmd === "enable" || cmd === "disable" || cmd === "uninstall") {
  const id = args[0];
  if (!id) { console.error("missing plugin id"); process.exit(1); }
  console.log(JSON.stringify(await api("POST", `/plugins/${encodeURIComponent(id)}/${cmd}`, {}), null, 2));
} else if (cmd === "list") {
  const data = await api("GET", "/plugins");
  for (const p of data.items || []) console.log(p.id, p.version, p.state, "enabled=" + p.enabled, "source=" + p.source);
} else {
  console.error("unknown command");
  process.exit(1);
}

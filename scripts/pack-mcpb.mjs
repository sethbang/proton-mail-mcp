#!/usr/bin/env node
// Build dist/proton-mail-mcp-<version>.mcpb, an MCP Bundle for one-click
// install in Claude Desktop and other MCPB hosts.
//
// The bundle is packed from a clean staging directory, never from the repo
// root: the root holds .env, .mcp.json and other local files with credentials,
// plus ~150 MB of dev dependencies. Staging copies only what the server needs
// at runtime and installs production dependencies from the lockfile.
//
// Usage: npm run build && npm run mcpb:pack
//
// Signing (optional): set MCPB_SIGN_CERT and MCPB_SIGN_KEY to PEM files, and
// MCPB_SIGN_INTERMEDIATE to the issuing CA's certificate, and the bundle is
// signed after packing and then verified. Signing must be the last step: any
// repack drops the signature. Keep the key outside the repo.

import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const pkg = JSON.parse(fs.readFileSync(path.join(root, "package.json"), "utf8"));
const manifest = JSON.parse(fs.readFileSync(path.join(root, "manifest.json"), "utf8"));

if (manifest.version !== pkg.version) {
  console.error(`manifest.json version ${manifest.version} != package.json version ${pkg.version}`);
  process.exit(1);
}
if (!fs.existsSync(path.join(root, "build", "index.js"))) {
  console.error("build/index.js is missing. Run `npm run build` first.");
  process.exit(1);
}

const stage = fs.mkdtempSync(path.join(os.tmpdir(), "pmm-mcpb-"));
const run = (cmd, args, cwd) => execFileSync(cmd, args, { cwd, stdio: "inherit" });

try {
  for (const entry of ["build", "manifest.json", "package.json", "package-lock.json", "README.md", "LICENSE"]) {
    fs.cpSync(path.join(root, entry), path.join(stage, entry), { recursive: true });
  }

  // --ignore-scripts: `prepare` would try to run tsc, which is a dev dependency.
  run("npm", ["ci", "--omit=dev", "--ignore-scripts", "--no-audit", "--no-fund"], stage);

  const outDir = path.join(root, "dist");
  fs.mkdirSync(outDir, { recursive: true });
  const out = path.join(outDir, `${pkg.name}-${pkg.version}.mcpb`);
  fs.rmSync(out, { force: true });
  run(path.join(root, "node_modules", ".bin", "mcpb"), ["pack", stage, out], root);
  console.log(`\nWrote ${path.relative(root, out)}`);

  const { MCPB_SIGN_CERT: cert, MCPB_SIGN_KEY: key, MCPB_SIGN_INTERMEDIATE: intermediate } = process.env;
  if (cert || key) {
    if (!cert || !key) throw new Error("Set both MCPB_SIGN_CERT and MCPB_SIGN_KEY to sign, or neither.");
    const mcpb = path.join(root, "node_modules", ".bin", "mcpb");
    run(
      mcpb,
      ["sign", out, "--cert", cert, "--key", key, ...(intermediate ? ["--intermediate", intermediate] : [])],
      root,
    );
    // `verify` checks the chain against this machine's trust store, as the
    // hosts do; a certificate they don't trust leaves the bundle "unsigned".
    run(mcpb, ["verify", out], root);
  } else {
    console.log("Not signed (MCPB_SIGN_CERT / MCPB_SIGN_KEY unset).");
  }
} finally {
  fs.rmSync(stage, { recursive: true, force: true });
}

import { pathToFileURL } from "node:url";
import fs from "node:fs";
const ROOT = process.env.APPROOT;
export async function resolve(spec, ctx, next) {
  if (spec.startsWith("@/")) {
    let p = ROOT + "/src/" + spec.slice(2);
    if (!fs.existsSync(p)) for (const e of [".ts", ".tsx", "/index.ts"]) if (fs.existsSync(p + e)) { p += e; break; }
    return { url: pathToFileURL(p).href, shortCircuit: true };
  }
  if (spec.startsWith(".") && ctx.parentURL?.startsWith("file:") && !/\.(m?js|json|ts|tsx)$/.test(spec)) {
    const base = new URL(spec, ctx.parentURL);
    for (const e of [".ts", ".tsx", "/index.ts"]) { const u = new URL(base.href + e); if (fs.existsSync(u)) return { url: u.href, shortCircuit: true }; }
  }
  return next(spec, ctx);
}
export async function load(url, ctx, next) {
  if (url.endsWith(".json")) return { format: "module", source: "export default " + fs.readFileSync(new URL(url), "utf8"), shortCircuit: true };
  return next(url, ctx);
}

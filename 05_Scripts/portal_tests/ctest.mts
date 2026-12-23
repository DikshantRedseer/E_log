import { readFile } from "node:fs/promises";
globalThis.fetch = (async (u: string) => { const f = decodeURIComponent(u.replace("/reference/", "public/reference/")); const b = await readFile(f); return { ok: true, arrayBuffer: async () => b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) }; }) as any;
const { buildClientFile } = await import("../src/lib/allplayers/clientFile.ts");
const b = await readFile(process.argv[2]);
const out = await buildClientFile(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength), "x - All players Nov26.xlsx");
console.log(out.fileName, out.month, out.linkedFormulaCount);
const { writeFile } = await import("node:fs/promises"); await writeFile(process.argv[3], Buffer.from(await out.blob.arrayBuffer()));

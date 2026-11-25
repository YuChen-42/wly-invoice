import { copyFile, mkdir, readFile, readdir, writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const require = createRequire(import.meta.url);
const pdf = dirname(require.resolve("pdfjs-dist/package.json"));
const zip = dirname(require.resolve("fflate/package.json"));
const jszip = dirname(require.resolve("jszip/package.json"));
const output = fileURLToPath(new URL(
  "../../wly-invoice-organization/assets/review-workbench/assets/vendor/", import.meta.url));

await mkdir(output, { recursive: true });
await copyFile(join(zip, "umd/index.js"), join(output, "fflate.js"));
await copyFile(join(zip, "LICENSE"), join(output, "fflate-LICENSE.txt"));
await copyFile(join(jszip, "dist/jszip.min.js"), join(output, "jszip.js"));
await copyFile(join(jszip, "LICENSE.markdown"), join(output, "jszip-LICENSE.txt"));
await copyFile(join(pdf, "LICENSE"), join(output, "pdfjs-LICENSE.txt"));
await build({
  entryPoints: [join(pdf, "build/pdf.mjs")],
  outfile: join(output, "pdf.js"),
  globalName: "pdfjsLib",
  bundle: true,
  format: "iife",
  target: "es2024",
  minify: true,
  legalComments: "eof",
});
// Chromium blocks module workers on file://. Bundle PDF.js as a classic Blob worker.
const workerBuild = await build({
  entryPoints: [join(pdf, "build/pdf.worker.mjs")],
  bundle: true,
  format: "iife",
  target: "es2024",
  minify: true,
  legalComments: "eof",
  write: false,
});
const worker = workerBuild.outputFiles[0].text;
await writeFile(join(output, "pdf-worker-source.js"),
  `globalThis.reviewPdfWorkerSource = ${JSON.stringify(worker)};\n`);
const resources = {};
for (const [kind, folder] of Object.entries({
  cMapUrl: "cmaps", standardFontDataUrl: "standard_fonts", wasmUrl: "wasm",
})) {
  resources[kind] = {};
  for (const name of (await readdir(join(pdf, folder))).sort()) {
    if (name.startsWith("LICENSE")) {
      await copyFile(join(pdf, folder, name), join(output, `pdfjs-${folder}-${name}.txt`));
    } else if (/\.(bcmap|pfb|ttf)$/.test(name) || ["jbig2.wasm", "openjpeg.wasm"].includes(name)) {
      resources[kind][name] = (await readFile(join(pdf, folder, name))).toString("base64");
    }
  }
}
await writeFile(join(output, "pdf-resources.js"),
  `globalThis.reviewPdfResources = ${JSON.stringify(resources)};\n`);

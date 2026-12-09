// Builds the dashboard as one static page for a Claude artifact:
//   npx vite build --config artifact/vite.config.ts
// app/qsc-platform.ts (ChatGPT hosting) is swapped for qsc-platform.claude.ts.
import path from "node:path";
import { fileURLToPath } from "node:url";
import react from "@vitejs/plugin-react";
import { defineConfig, type Plugin } from "vite";

const here = path.dirname(fileURLToPath(import.meta.url)),
  project = path.resolve(here, ".."),
  claudePlatform = path.resolve(here, "qsc-platform.claude.ts");

const useClaudePlatform = (): Plugin => ({
  name: "qsc-claude-platform",
  enforce: "pre",
  resolveId(source, importer) {
    if (
      importer &&
      !importer.endsWith("qsc-platform.claude.ts") &&
      /(^|\/)qsc-platform(\.ts)?$/.test(source) &&
      !source.endsWith(".claude.ts")
    )
      return claudePlatform;
    return null;
  },
});

export default defineConfig({
  root: here,
  base: "./",
  publicDir: false,
  plugins: [useClaudePlatform(), react()],
  css: { postcss: project },
  build: {
    outDir: path.resolve(project, "dist-artifact"),
    emptyOutDir: true,
    chunkSizeWarningLimit: 6000,
    rollupOptions: { output: { inlineDynamicImports: true } },
  },
});

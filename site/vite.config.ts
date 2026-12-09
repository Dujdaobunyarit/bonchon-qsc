// Builds the dashboard as one static page for a GitHub Pages site (data in Supabase):
//   npx vite build --config site/vite.config.ts
// app/qsc-platform.ts (ChatGPT hosting) is swapped for qsc-platform.supabase.ts.
import path from "node:path";
import { fileURLToPath } from "node:url";
import react from "@vitejs/plugin-react";
import { defineConfig, type Plugin } from "vite";

const here = path.dirname(fileURLToPath(import.meta.url)),
  project = path.resolve(here, ".."),
  supabasePlatform = path.resolve(here, "qsc-platform.supabase.ts");

const useSupabasePlatform = (): Plugin => ({
  name: "qsc-supabase-platform",
  enforce: "pre",
  resolveId(source, importer) {
    if (
      importer &&
      !importer.endsWith("qsc-platform.supabase.ts") &&
      /(^|\/)qsc-platform(\.ts)?$/.test(source) &&
      !source.endsWith(".supabase.ts")
    )
      return supabasePlatform;
    return null;
  },
});

export default defineConfig({
  root: here,
  base: "./",
  publicDir: false,
  plugins: [useSupabasePlatform(), react()],
  css: { postcss: project },
  build: {
    outDir: path.resolve(project, "dist-site"),
    emptyOutDir: true,
    chunkSizeWarningLimit: 6000,
    rollupOptions: { output: { inlineDynamicImports: true } },
  },
});

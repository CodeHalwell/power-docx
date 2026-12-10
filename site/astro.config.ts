import { readFileSync } from "node:fs";
import { defineConfig } from "astro/config";

/**
 * Single source of truth for the release number: the Python package itself.
 * Reading it at build time means the site can never advertise a stale version.
 */
function readPackageVersion(): string {
  const initPy = readFileSync(new URL("../src/power_docx/__init__.py", import.meta.url), "utf8");
  const match = /^__version__\s*=\s*["']([^"']+)["']/m.exec(initPy);
  if (!match?.[1]) {
    throw new Error("Could not find __version__ in src/power_docx/__init__.py");
  }
  return match[1];
}

// https://docs.astro.build/en/reference/configuration-reference/
export default defineConfig({
  // GitHub Pages project site: https://codehalwell.github.io/power-docx/
  site: "https://codehalwell.github.io",
  base: "/power-docx",
  trailingSlash: "ignore",
  build: {
    format: "directory",
  },
  vite: {
    define: {
      __POWER_DOCX_VERSION__: JSON.stringify(readPackageVersion()),
    },
  },
});

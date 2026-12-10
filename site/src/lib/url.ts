/**
 * Prefix an internal path with the configured `base` ("/power-docx").
 *
 * GitHub Pages serves this project site from a sub-path, so every internal
 * link must go through here rather than starting with a bare "/".
 */
export function withBase(path = ""): string {
  const base = import.meta.env.BASE_URL.replace(/\/+$/, "");
  const clean = path.replace(/^\/+/, "");
  return clean ? `${base}/${clean}` : `${base}/`;
}

/** Link into the Sphinx user guide / API reference, deployed under /docs/. */
export function docsUrl(page = ""): string {
  return withBase(`docs/${page.replace(/^\/+/, "")}`);
}

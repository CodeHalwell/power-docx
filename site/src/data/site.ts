export const VERSION: string = __POWER_DOCX_VERSION__;

export const REPO = "CodeHalwell/power-docx";
export const REPO_URL = `https://github.com/${REPO}`;

export const site = {
  name: "power-docx",
  tagline: "Page-aware Word documents from Python",
  description:
    "power-docx is the actively maintained fork of python-docx, built for coding agents: " +
    "measure the text column, fit tables and images to it, lint, render and validate " +
    "Word documents before you save.",
  pythonVersions: "3.10–3.15",
  license: "MIT",
} as const;

export const links = {
  repo: REPO_URL,
  issues: `${REPO_URL}/issues`,
  pypi: "https://pypi.org/project/power-docx/",
  changelog: `${REPO_URL}/blob/master/HISTORY.rst`,
  roadmap: `${REPO_URL}/blob/master/ROADMAP.md`,
  contributing: `${REPO_URL}/blob/master/CONTRIBUTING.md`,
  license: `${REPO_URL}/blob/master/LICENSE`,
  examples: `${REPO_URL}/tree/master/examples`,
  realWorld: `${REPO_URL}/tree/master/examples/real_world`,
  skill: `${REPO_URL}/tree/master/src/power_docx/skill`,
  upstream: "https://github.com/python-openxml/python-docx",
  powerPptx: "https://github.com/CodeHalwell/power-pptx",
} as const;

/** Source of a file on the default branch. */
export function sourceUrl(path: string): string {
  return `${REPO_URL}/blob/master/${path}`;
}

import type { IconName } from "../components/Icon.astro";

export interface Feature {
  title: string;
  module: string;
  icon: IconName;
  body: string;
  api: readonly string[];
  docs: string;
}

export const features: readonly Feature[] = [
  {
    title: "Page geometry",
    module: "power_docx.layout",
    icon: "ruler",
    body: "PageSize presets and ContentBox give you each section's real text column. Pictures and tables are sized from it, so they fit by construction.",
    api: ["doc.content_width", "col_ratios=[...]", "fit_to_width=True"],
    docs: "user/layout.html",
  },
  {
    title: "Lint, tidy and audit",
    module: "power_docx.lint",
    icon: "shield",
    body: "Seven checks for what slips through, from tables wider than the column to orphaned headings and broken style references. Four fix themselves.",
    api: ["doc.lint()", "doc.tidy()", "power-docx lint"],
    docs: "user/lint.html",
  },
  {
    title: "Font metrics and pagination",
    module: "power_docx.text.measurement",
    icon: "type",
    body: "Measure text with real font metrics, estimate lines and pages before you save, and keep headings attached to the paragraphs they introduce.",
    api: ["measure_text()", "estimate_pages()", "TextFitter"],
    docs: "user/measurement.html",
  },
  {
    title: "Declarative specs",
    module: "power_docx.compose",
    icon: "braces",
    body: "Describe a document in JSON or YAML. Errors name the exact field and suggest a fix; safe=True confines every file path to a base directory.",
    api: ["from_yaml()", "SpecError.path", "{{vars}}"],
    docs: "user/compose.html",
  },
  {
    title: "Design tokens and themes",
    module: "power_docx.design",
    icon: "palette",
    body: "Presets or a seed colour become named Word styles and theme1.xml, checked for WCAG contrast and colour blindness. Report, memo, letter and article recipes.",
    api: ["DesignTokens", "tokens.apply_to(doc)", "report()"],
    docs: "user/design.html",
  },
  {
    title: "Render and review",
    module: "power_docx.render",
    icon: "eye",
    body: "Headless LibreOffice rendering to PDF and PNG, contact sheets and review bundles, so an agent can look at the pages it produced.",
    api: ["render_pages()", "doc.review()", "power-docx review"],
    docs: "user/render.html",
  },
  {
    title: "Offline validation",
    module: "power_docx.validation",
    icon: "file-check",
    body: "Bundled ECMA-376 schemas, Word repair-trigger checks and a save, reopen, save diff. Catches the files Word offers to repair, with no network and no Word.",
    api: ["doc.validate()", "validate_document()"],
    docs: "user/validation.html",
  },
  {
    title: "Bundled agent skill",
    module: "power_docx.skill",
    icon: "bot",
    body: "SKILL.md and 14 topic guides ship inside the wheel. One command puts them where Claude Code and other agent harnesses look for skills.",
    api: ["power-docx-skill install"],
    docs: "user/agents.html",
  },
];

export interface Step {
  verb: string;
  api: string;
  body: string;
}

/** The page-aware authoring loop, in order. */
export const loop: readonly Step[] = [
  { verb: "Measure", api: "doc.content_box", body: "Read the real text column for every section." },
  { verb: "Build", api: "col_ratios · fit_to_width", body: "Size tables and images from it, not from guesses." },
  { verb: "Lint", api: "doc.lint() → doc.tidy()", body: "Catch overflow, orphans and broken styles. Fix the safe ones." },
  { verb: "Render", api: "doc.render_pages()", body: "Look at the pages the way a reviewer would." },
  { verb: "Validate", api: "doc.validate()", body: "Schema, repair triggers and round-trip. Then ship." },
];

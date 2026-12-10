/**
 * Code shown in the "See it in code" tabs. Each file is imported verbatim
 * from src/snippets/, and tests/test_site_snippets.py executes them, so the
 * site never shows code that does not run.
 */
import briefYaml from "../snippets/brief.yaml?raw";
import composePy from "../snippets/compose.py?raw";
import designPy from "../snippets/design.py?raw";
import layoutPy from "../snippets/layout.py?raw";
import lintPy from "../snippets/lint.py?raw";
import validatePy from "../snippets/validate.py?raw";

export interface SampleFile {
  name: string;
  lang: "python" | "yaml";
  code: string;
}

export interface Sample {
  id: string;
  label: string;
  title: string;
  body: string;
  points: readonly string[];
  docs: string;
  files: readonly SampleFile[];
}

const py = (name: string, code: string): SampleFile => ({ name, lang: "python", code: code.trimEnd() });

export const samples: readonly Sample[] = [
  {
    id: "layout",
    label: "Layout",
    title: "Size everything from the text column",
    body: "Every section knows its page size, margins and gutter. power-docx turns that into a ContentBox, so widths are computed rather than guessed.",
    points: [
      "Tables from ratios, with exact twips that sum to the column",
      "Pictures clamped proportionally and never upscaled",
      "Orientation flips that swap dimensions and unlink headers",
    ],
    docs: "user/layout.html",
    files: [py("layout.py", layoutPy)],
  },
  {
    id: "lint",
    label: "Lint & tidy",
    title: "Catch what slipped through",
    body: "lint() is strictly read-only and reports in plain text, JSON or SARIF. tidy() applies only the fixes that are safe to automate.",
    points: [
      "TableTooWide and ImageTooWide against each section's column",
      "OrphanHeading, WidowLine, EmptyHeading and broken styles",
      "lint_on_save = \"raise\" as a gate in generators and tests",
    ],
    docs: "user/lint.html",
    files: [py("lint.py", lintPy)],
  },
  {
    id: "compose",
    label: "Compose",
    title: "Let a model write the spec",
    body: "A JSON or YAML spec is a natural output format for an LLM. Mistakes come back with a path and a suggestion it can act on.",
    points: [
      "Headings, rich runs, lists, tables, callouts, images and comments",
      "{{var}} interpolation and multi-section page setup",
      "safe=True keeps untrusted specs inside base_dir",
    ],
    docs: "user/compose.html",
    files: [{ name: "brief.yaml", lang: "yaml", code: briefYaml.trimEnd() }, py("compose.py", composePy)],
  },
  {
    id: "design",
    label: "Design",
    title: "On brand, and accessible",
    body: "Design tokens map onto the things Word understands: named styles and the document theme. Recipes give you a lint-clean starting point.",
    points: [
      "Five Word-tuned presets, seed-colour harmonies or your own JSON/YAML",
      "WCAG contrast and colour-blindness checks before you save",
      "report, memo, letter and article skeletons",
    ],
    docs: "user/design.html",
    files: [py("design.py", designPy)],
  },
  {
    id: "validate",
    label: "Validate",
    title: "No \"Word found unreadable content\"",
    body: "Validation runs offline against the bundled ISO/IEC 29500 schemas, checks the package for known repair triggers and diffs a full round-trip.",
    points: [
      "Out-of-order elements lxml accepts but Word rejects",
      "Dangling relationships, duplicate IDs and content-type gaps",
      "Page estimates from font metrics, always flagged as estimates",
    ],
    docs: "user/validation.html",
    files: [py("validate.py", validatePy)],
  },
];

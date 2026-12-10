/**
 * The 30-document real-world showcase bank (examples/real_world/).
 *
 * Copy is condensed from examples/real_world/README.md. Page counts and
 * structure stats come from gallery.json, which site/scripts/render_gallery.py
 * regenerates together with the thumbnails in src/assets/gallery/.
 */
import type { ImageMetadata } from "astro";
import manifest from "./gallery.json";

export type Category =
  | "executive"
  | "engineering"
  | "legal"
  | "research"
  | "marketing"
  | "people";

export const categories: Record<Category, string> = {
  executive: "Executive & finance",
  engineering: "Engineering",
  legal: "Legal & procurement",
  research: "Research & regulated",
  marketing: "Marketing & customers",
  people: "People & global ops",
};

interface ShowcaseCopy {
  slug: string;
  title: string;
  audience: string;
  category: Category;
  summary: string;
  tags: readonly string[];
}

interface ManifestEntry {
  slug: string;
  pages: number;
  page_shown: number;
  sections: number;
  tables: number;
  images: number;
  comments: number;
}

export interface ShowcaseDoc extends ShowcaseCopy {
  number: string;
  pages: number;
  pageShown: number;
  sections: number;
  tables: number;
  images: number;
  comments: number;
  thumbnail: ImageMetadata;
  sourcePath: string;
}

const copy: readonly ShowcaseCopy[] = [
  {
    slug: "01_quarterly_board_report",
    title: "Quarterly board report",
    audience: "Board of Directors / CFO",
    category: "executive",
    summary: "KPI card strip, labelled column chart and an unlinked A4 landscape P&L appendix.",
    tags: ["report recipe", "theme1.xml", "landscape section"],
  },
  {
    slug: "02_engineering_rfc",
    title: "Engineering RFC",
    audience: "Staff engineers / architecture",
    category: "engineering",
    summary: "Seeded design tokens with WCAG checks, an architecture diagram and a merged alternatives matrix.",
    tags: ["DesignTokens.from_seed", "unique_cells", "Code style"],
  },
  {
    slug: "03_commercial_invoice_and_sow",
    title: "Invoice & statement of work",
    audience: "Finance / legal / procurement",
    category: "legal",
    summary: "Odd/even headers, a tab-stop letterhead, nested milestone table and merged totals.",
    tags: ["odd/even headers", "nested table", "merged cells"],
  },
  {
    slug: "04_security_audit_briefing",
    title: "Security audit briefing",
    audience: "CISO / board risk committee",
    category: "executive",
    summary: "One-page risk briefing with a Pillow-drawn heatmap and a severity-coded register.",
    tags: ["audit()", "doc.review()", "1 page"],
  },
  {
    slug: "05_research_whitepaper",
    title: "Research whitepaper",
    audience: "Research / technical leadership",
    category: "research",
    summary: "Serif editorial typography, a continuous section break and a hanging-indent bibliography.",
    tags: ["article recipe", "estimate_pages()", "continuous section"],
  },
  {
    slug: "06_product_launch_playbook",
    title: "Product launch playbook",
    audience: "Product marketing / field GTM",
    category: "marketing",
    summary: "Built entirely from a declarative spec, including a landscape competitive battlecard.",
    tags: ["from_spec(safe=True)", "{{var}}", "landscape"],
  },
  {
    slug: "07_clinical_trial_protocol",
    title: "Clinical trial protocol",
    audience: "Clinical / regulatory QA",
    category: "research",
    summary: "A4 with a binding gutter, running header tables and a merged schedule of assessments.",
    tags: ["A4 + gutter", "lint_on_save", "merged cells"],
  },
  {
    slug: "08_executive_offer_letter",
    title: "Executive offer letter",
    audience: "HR / executive recruiting",
    category: "people",
    summary: "Letter recipe on Executive-size stationery with an equity vesting table.",
    tags: ["letter recipe", "PageSize.EXECUTIVE", "signatures"],
  },
  {
    slug: "09_incident_postmortem_memo",
    title: "Incident postmortem memo",
    audience: "SRE / engineering leadership",
    category: "engineering",
    summary: "Memo recipe with a latency chart, exact-width UTC timeline and a multi-run comment.",
    tags: ["memo recipe", "col_widths", "doc.tidy()"],
  },
  {
    slug: "10_multilingual_global_handbook",
    title: "Multilingual global handbook",
    audience: "Global operations / legal",
    category: "people",
    summary: "Seven languages including CJK, across three mixed-orientation sections.",
    tags: ["TextFitter", "truncate_text", "3 orientations"],
  },
  {
    slug: "11_executive_one_pager",
    title: "Executive one-pager",
    audience: "C-suite / investors",
    category: "executive",
    summary: "Dense single page: KPI strip, bar chart, milestones table and a tab-stop footer.",
    tags: ["add_hyperlink()", "add_right_tab_stop()", "1 page"],
  },
  {
    slug: "12_modern_resume_cv",
    title: "Modern résumé",
    audience: "Recruiting / careers",
    category: "people",
    summary: "Clean technical CV with right-aligned tab-stop dates and section dividers.",
    tags: ["tab stops", "hyperlinks", "1 page"],
  },
  {
    slug: "13_press_release",
    title: "Press release",
    audience: "PR / media relations",
    category: "marketing",
    summary: "Newsroom wire release with dateline, shaded pull quote and media contact footer.",
    tags: ["pull quote", "shading", "1 page"],
  },
  {
    slug: "14_purchase_order",
    title: "Purchase order",
    audience: "Procurement / accounts payable",
    category: "legal",
    summary: "Vendor / ship-to / bill-to grid and a 10-line itemised table with merged totals.",
    tags: ["col_ratios", "merged rows", "1 page"],
  },
  {
    slug: "15_saas_customer_qbr",
    title: "SaaS customer QBR",
    audience: "Customer success / accounts",
    category: "marketing",
    summary: "Usage vs adoption chart, a RAG health scorecard and a mutual action plan.",
    tags: ["KPI cards", "comments", "charts"],
  },
  {
    slug: "16_rfp_vendor_evaluation",
    title: "RFP vendor evaluation",
    audience: "Enterprise architecture / IT",
    category: "legal",
    summary: "Portrait summary plus a landscape weighted scoring matrix and three-year TCO.",
    tags: ["add_landscape_section()", "scoring matrix", "charts"],
  },
  {
    slug: "17_api_developer_guide",
    title: "API developer guide",
    audience: "Developers / platform",
    category: "engineering",
    summary: "REST reference with curl and JSON payloads and independently restarted numbered lists.",
    tags: ["add_numbered_list()", "Code Char", "error matrix"],
  },
  {
    slug: "18_marketing_case_study",
    title: "Customer case study",
    audience: "Product marketing / sales",
    category: "marketing",
    summary: "Metric callout banner, before/after table and an executive testimonial.",
    tags: ["callouts", "comparison table", "bar chart"],
  },
  {
    slug: "19_quarterly_newsletter",
    title: "Quarterly newsletter",
    audience: "Internal comms / all-hands",
    category: "marketing",
    summary: "Magazine-style masthead with a borderless two-column feature layout.",
    tags: ["borderless tables", "masthead", "events calendar"],
  },
  {
    slug: "20_onboarding_checklist",
    title: "Onboarding workbook",
    audience: "Engineering enablement",
    category: "engineering",
    summary: "30/60/90-day plan with setup steps, a shell snippet and a three-party sign-off.",
    tags: ["checklists", "restarted lists", "signatures"],
  },
  {
    slug: "21_master_services_agreement",
    title: "Master services agreement",
    audience: "Corporate legal / GC",
    category: "legal",
    summary: "US Legal page size with odd/even headers, eight articles and legal redline comments.",
    tags: ["PageSize.LEGAL", "comments", "exhibits"],
  },
  {
    slug: "22_multi_page_financial_ledger",
    title: "Multi-page financial ledger",
    audience: "Accounting / audit",
    category: "executive",
    summary: "65 GL accounts splitting across pages with repeating headers and rows that never split.",
    tags: ["repeat header", "cant_split", "3 pages"],
  },
  {
    slug: "23_architecture_runbook",
    title: "DR failover runbook",
    audience: "Site reliability / ops",
    category: "engineering",
    summary: "Failover topology, all four callout tones and an escalation matrix.",
    tags: ["add_callout()", "procedures", "diagram"],
  },
  {
    slug: "24_yaml_board_deck_brief",
    title: "YAML board brief",
    audience: "Board / FP&A",
    category: "executive",
    summary: "Built entirely from YAML: callouts, dividers, styled tables and a landscape appendix.",
    tags: ["from_yaml(safe=True)", "page_numbers", "styled tables"],
  },
  {
    slug: "25_product_catalog_sheet",
    title: "Product catalogue sheet",
    audience: "Hardware sales / marketing",
    category: "marketing",
    summary: "Six high-DPI product tiles embedded inside table cells, plus tiered pricing.",
    tags: ["images in cells", "fit_to()", "pricing matrix"],
  },
  {
    slug: "26_annual_sustainability_report",
    title: "Annual sustainability report",
    audience: "ESG / stakeholders",
    category: "research",
    summary: "Three chart types, GRI/SASB disclosures and an A4 landscape facility ledger.",
    tags: ["3 charts", "landscape ledger", "multi-section"],
  },
  {
    slug: "27_academic_thesis_chapter",
    title: "Thesis chapter",
    audience: "Academia / publishing",
    category: "research",
    summary: "A4 with gutter, 1.45 line spacing, an algorithm listing, figures and references.",
    tags: ["first-line indent", "figures", "hanging indent"],
  },
  {
    slug: "28_merger_due_diligence_report",
    title: "M&A due diligence report",
    audience: "Investment committee",
    category: "executive",
    summary: "Synergy chart and a Tabloid 11×17 landscape DCF matrix with reviewer comments.",
    tags: ["PageSize.TABLOID", "comments", "sign-off"],
  },
  {
    slug: "29_enterprise_training_manual",
    title: "Training manual",
    audience: "Developer academy / L&D",
    category: "engineering",
    summary: "Five-page workshop with code labs, a design-token reference and an answer key.",
    tags: ["5 pages", "code labs", "token presets"],
  },
  {
    slug: "30_full_capability_compendium",
    title: "Full capability compendium",
    audience: "Full-surface reference",
    category: "engineering",
    summary: "Six sections across four page sizes, a 48-row multi-page table and live validation gates.",
    tags: ["6 sections", "validate_document()", "CJK"],
  },
];

const thumbs = import.meta.glob<{ default: ImageMetadata }>("../assets/gallery/*.webp", {
  eager: true,
});

function thumbnailFor(slug: string): ImageMetadata {
  const mod = thumbs[`../assets/gallery/${slug}.webp`];
  if (!mod) {
    throw new Error(`Missing gallery thumbnail for ${slug}; run site/scripts/render_gallery.py`);
  }
  return mod.default;
}

const stats = new Map<string, ManifestEntry>(
  (manifest as ManifestEntry[]).map((entry) => [entry.slug, entry]),
);

if (stats.size !== copy.length) {
  throw new Error(
    `gallery.json has ${stats.size} entries but showcase.ts describes ${copy.length}; ` +
      "keep them in step when adding or removing examples.",
  );
}

export const showcase: readonly ShowcaseDoc[] = copy.map((doc) => {
  const s = stats.get(doc.slug);
  if (!s) {
    throw new Error(`No gallery.json entry for ${doc.slug}; run site/scripts/render_gallery.py`);
  }
  return {
    ...doc,
    number: doc.slug.slice(0, 2),
    pages: s.pages,
    pageShown: s.page_shown,
    sections: s.sections,
    tables: s.tables,
    images: s.images,
    comments: s.comments,
    thumbnail: thumbnailFor(doc.slug),
    sourcePath: `examples/real_world/${doc.slug}.py`,
  };
});

/** A varied selection for the home page preview. */
export const featuredSlugs: readonly string[] = [
  "11_executive_one_pager",
  "02_engineering_rfc",
  "28_merger_due_diligence_report",
  "17_api_developer_guide",
  "26_annual_sustainability_report",
  "14_purchase_order",
];

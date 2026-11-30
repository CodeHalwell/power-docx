# Real-world showcase bank

Ten publication-grade Microsoft Word (`.docx`) documents spanning finance,
engineering, legal/procurement, cybersecurity, academic research, go-to-market,
clinical regulatory, HR, SRE, and global multilingual operations — built
entirely with `power-docx`.

Every script has its own curated brand identity in [`_brands.py`](_brands.py),
lints cleanly before save, and passes offline ISO/IEC 29500 (ECMA-376) XSD
validation plus save → reopen → save round-trip fidelity verification.

## Catalog

| # | Script | Domain / Audience | Headline `power-docx` Capabilities |
|---|---|---|---|
| 01 | [`01_quarterly_board_report.py`](01_quarterly_board_report.py) | Board of Directors / CFO | `report` recipe, `BOARD_NAVY` tokens & `theme1.xml`, KPI card strip, Pillow column chart (`fit_to_width=True`), unlinked A4 landscape appendix, status-tinted repeating-header table, review comments |
| 02 | [`02_engineering_rfc.py`](02_engineering_rfc.py) | Staff Engineers / Architecture | `DesignTokens.from_seed(..., harmony="analogous")`, WCAG contrast & CVD checks, tab-stop metadata, Pillow block-architecture diagram, merged group-header alternatives matrix, `Code` / `Code Char` styles, review comment |
| 03 | [`03_commercial_invoice_and_sow.py`](03_commercial_invoice_and_sow.py) | Finance / Legal / Procurement | `odd_and_even_pages_header_footer`, tab-stop letterhead, nested milestone table inside a table cell, merged subtotal/tax/total invoice rows, dual signature block |
| 04 | [`04_security_audit_briefing.py`](04_security_audit_briefing.py) | CISO / Board Risk Committee | `CYBER_CRIMSON` palette, Pillow 4×4 risk heatmap, severity-coded findings register, pull quote, read-only `audit()`, static `doc.review(..., render=False)` bundle verification |
| 05 | [`05_research_whitepaper.py`](05_research_whitepaper.py) | Research / Technical Leadership | `article` recipe, serif editorial typography, **continuous section** break, Pillow dual-line chart, hanging-indent bibliography, `measure_text()` / `estimate_lines()` / `estimate_pages()` |
| 06 | [`06_product_launch_playbook.py`](06_product_launch_playbook.py) | Product Marketing / Field GTM | **100% declarative `compose.from_spec()`** (`safe=True`), `{{var}}` interpolation, custom inline style, nested ordered/unordered lists, spanned table, landscape competitive battlecard, `lint: "raise"` |
| 07 | [`07_clinical_trial_protocol.py`](07_clinical_trial_protocol.py) | Clinical / Regulatory QA | ISO **A4** + **0.25in binding gutter**, running header tables (`_Header.add_table`), multi-level merged Schedule of Assessments matrix, SAE workflow diagram, `lint_on_save = "raise"` |
| 08 | [`08_executive_offer_letter.py`](08_executive_offer_letter.py) | HR / Executive Recruiting | `letter` recipe on **`PageSize.EXECUTIVE`** stationery, compensation & equity vesting table, shaded executive benefits callout, dual-party signature block |
| 09 | [`09_incident_postmortem_memo.py`](09_incident_postmortem_memo.py) | SRE / Engineering Leadership | `memo` recipe, Pillow latency-spike chart, exact `col_widths` UTC timeline table, multi-run comment spanning a metric phrase, explicit `doc.tidy()` pass |
| 10 | [`10_multilingual_global_handbook.py`](10_multilingual_global_handbook.py) | Global Operations / Legal | Multilingual Unicode & CJK/accented text (EN/FR/DE/ES/JA/ZH/KO), `TextFitter` & `truncate_text`, **3 mixed orientations** (Letter Portrait → A4 Landscape → Letter Portrait), `iter_inner_content()` |

## Build all 10 documents

```bash
python examples/real_world/build_all.py                # build & validate all 10 into _out/
python examples/real_world/build_all.py 01 06 10       # build selected scripts only
python examples/real_world/build_all.py --review       # also generate review bundles
python examples/real_world/build_all.py --verify-only  # validate in temp dir without writing _out/
```

## Build a single document

Each script also runs standalone and saves its `.docx` into `examples/real_world/_out/`:

```bash
python examples/real_world/01_quarterly_board_report.py
python examples/real_world/06_product_launch_playbook.py
```

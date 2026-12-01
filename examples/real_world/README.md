# Real-world showcase bank

Thirty publication-grade Microsoft Word (`.docx`) documents spanning 1-page
executive briefs to an 8-page multi-geometry capability compendium across
finance, engineering, legal/procurement, cybersecurity, academic research,
go-to-market, clinical regulatory, HR, SRE, ESG, M&A due diligence, enterprise
training, and global multilingual operations — built entirely with `power-docx`.

Every script uses one of 20 curated `DesignTokens` brand identities in
[`_brands.py`](_brands.py), passes `Document.lint()` cleanly before save, passes
offline ISO/IEC 29500 (ECMA-376) XSD validation plus save → reopen → save
round-trip fidelity verification, and has been visually inspected as rendered
PNG pages via `power-docx review`.

## Catalog (30 documents)

| # | Script | Domain / Audience | Headline `power-docx` Capabilities |
|---|---|---|---|
| 01 | [`01_quarterly_board_report.py`](01_quarterly_board_report.py) | Board of Directors / CFO | `report` recipe, `BOARD_NAVY` tokens & `theme1.xml`, KPI card strip, TrueType-labeled column chart, unlinked A4 landscape P&L appendix, review comments |
| 02 | [`02_engineering_rfc.py`](02_engineering_rfc.py) | Staff Engineers / Architecture | `DesignTokens.from_seed(..., harmony="analogous")`, WCAG contrast & CVD checks, block-architecture diagram, merged alternatives matrix (`_Row.unique_cells`), `Code` / `Code Char` |
| 03 | [`03_commercial_invoice_and_sow.py`](03_commercial_invoice_and_sow.py) | Finance / Legal / Procurement | `odd_and_even_pages_header_footer`, tab-stop letterhead, nested milestone table inside a cell, merged subtotal/tax/total invoice rows, border-based dual signatures |
| 04 | [`04_security_audit_briefing.py`](04_security_audit_briefing.py) | CISO / Board Risk Committee | Compact 1-page executive risk briefing, `CYBER_CRIMSON` palette, 4×4 Pillow risk heatmap, severity-coded register, `audit()`, static `doc.review(..., render=False)` |
| 05 | [`05_research_whitepaper.py`](05_research_whitepaper.py) | Research / Technical Leadership | `article` recipe, serif editorial typography, **continuous section** break, dual-line trend chart, hanging-indent bibliography, `measure_text()` / `estimate_pages()` |
| 06 | [`06_product_launch_playbook.py`](06_product_launch_playbook.py) | Product Marketing / Field GTM | **100% declarative `compose.from_spec()`** (`safe=True`), `{{var}}` interpolation, nested lists, spanned table, landscape competitive battlecard with unlinked header |
| 07 | [`07_clinical_trial_protocol.py`](07_clinical_trial_protocol.py) | Clinical / Regulatory QA | ISO **A4** + **0.25in binding gutter**, running header tables, multi-level merged Schedule of Assessments (`_Row.unique_cells`), SAE workflow diagram, `lint_on_save = "raise"` |
| 08 | [`08_executive_offer_letter.py`](08_executive_offer_letter.py) | HR / Executive Recruiting | `letter` recipe on **`PageSize.EXECUTIVE`** stationery, compensation & equity vesting table, shaded executive benefits callout, border-based dual signatures |
| 09 | [`09_incident_postmortem_memo.py`](09_incident_postmortem_memo.py) | SRE / Engineering Leadership | `memo` recipe, latency-spike chart, exact `col_widths` UTC timeline table, multi-run comment spanning a metric phrase, explicit `doc.tidy()` pass |
| 10 | [`10_multilingual_global_handbook.py`](10_multilingual_global_handbook.py) | Global Operations / Legal | Unicode & CJK/accented text (EN/FR/DE/ES/JA/ZH/KO), `TextFitter` & `truncate_text`, **3 mixed orientations** (Letter Portrait → A4 Landscape → Letter Portrait) |
| 11 | [`11_executive_one_pager.py`](11_executive_one_pager.py) | C-Suite / Investors | Dense **1-page** executive brief, 4-card KPI strip, horizontal bar chart, 3-column strategic milestones table, clickable `add_hyperlink()`, `add_right_tab_stop()` footer |
| 12 | [`12_modern_resume_cv.py`](12_modern_resume_cv.py) | Recruiting / Career | Clean **1-page** modern technical resume, right-aligned tab-stop dates, section dividers, clickable GitHub/LinkedIn hyperlinks, dense single-page typography |
| 13 | [`13_press_release.py`](13_press_release.py) | PR / Media Relations | Formal **1-page** newsroom wire release, dateline, shaded executive pull quote, product highlights, media contact footer, `###` end mark |
| 14 | [`14_purchase_order.py`](14_purchase_order.py) | Procurement / AP | **1-page** commercial Purchase Order, 3-column Vendor/Ship-To/Bill-To grid, 10-SKU itemized BOM table with merged freight/tax/total rows, dual approval signatures |
| 15 | [`15_saas_customer_qbr.py`](15_saas_customer_qbr.py) | Customer Success / Accounts | 3-page SaaS QBR, KPI cards, dual-line usage vs. adoption chart, RAG health scorecard, review comment, mutual action plan |
| 16 | [`16_rfp_vendor_evaluation.py`](16_rfp_vendor_evaluation.py) | Enterprise Architecture / IT | Portrait executive summary + **Letter Landscape** weighted scoring matrix & 3-year TCO table, pros/cons comparison cards, horizontal score ranking chart |
| 17 | [`17_api_developer_guide.py`](17_api_developer_guide.py) | Developers / Platform | 3-page REST API reference, architecture diagram, `Code` / `Code Char` curl & JSON payloads, **3 independently restarted numbered lists** (`add_numbered_list()`), error matrix |
| 18 | [`18_marketing_case_study.py`](18_marketing_case_study.py) | Product Marketing / Sales | Customer case study with metric callout banner, before/after comparison table, executive testimonial pull quote, bar chart impact graphic |
| 19 | [`19_quarterly_newsletter.py`](19_quarterly_newsletter.py) | Internal Comms / All-Hands | Magazine-style masthead banner, borderless 2-column feature layout with embedded product card, spotlight awards table, upcoming events calendar |
| 20 | [`20_onboarding_checklist.py`](20_onboarding_checklist.py) | Engineering Enablement | 30/60/90-day onboarding workbook, restarted setup steps, shell verification snippet, milestone checklist table, border-based 3-party manager/buddy/hire sign-off |
| 21 | [`21_master_services_agreement.py`](21_master_services_agreement.py) | Corporate Legal / GC | **US Legal (`8.5"×14"`)** contract with odd/even headers, Articles 1–8 + Exhibit A subscription fee schedule, 3 legal redline comments, execution signature block |
| 22 | [`22_multi_page_financial_ledger.py`](22_multi_page_financial_ledger.py) | Accounting / Audit | 3-page general ledger with **65 departmental GL accounts** splitting across pages with `<w:tblHeader/>` repeating headers, `<w:cantSplit/>` rows, and variance commentary |
| 23 | [`23_architecture_runbook.py`](23_architecture_runbook.py) | Site Reliability / Ops | Multi-region DR failover runbook, failover topology diagram, all 4 semantic callout tones (`info`/`success`/`warning`/`danger`), 4 restarted procedures, escalation matrix |
| 24 | [`24_yaml_board_deck_brief.py`](24_yaml_board_deck_brief.py) | Board of Directors / FP&A | **100% declarative `compose.from_yaml()`** (`safe=True`) exercising `callout`, `divider`, `url` hyperlinks, `styled: true` tables, `page_numbers` footers, and landscape appendix |
| 25 | [`25_product_catalog_sheet.py`](25_product_catalog_sheet.py) | Hardware Sales / Marketing | Visual hardware catalog with **6 high-DPI PNG product tiles embedded inside table cells**, tiered volume pricing matrix, starter bundle callout |
| 26 | [`26_annual_sustainability_report.py`](26_annual_sustainability_report.py) | ESG / Stakeholders | Multi-page ESG report combining 3 chart types (column bar, horizontal bar, dual-line), GRI/SASB disclosures, and an unlinked **A4 Landscape** global facility ledger |
| 27 | [`27_academic_thesis_chapter.py`](27_academic_thesis_chapter.py) | Academia / Publishing | A4 dissertation chapter with binding gutter, 1.45 line spacing, first-line paragraph indents, pseudocode Algorithm 1, 2 figures, 2 empirical tables, hanging-indent references |
| 28 | [`28_merger_due_diligence_report.py`](28_merger_due_diligence_report.py) | Investment Committee / M&A | Multi-section M&A diligence report with synergy chart, **Tabloid `11"×17"` Landscape** DCF & valuation matrix, legal/CTO comments, 3-party IC sign-off |
| 29 | [`29_enterprise_training_manual.py`](29_enterprise_training_manual.py) | Developer Academy / L&D | 5-page workshop manual with syllabus, 3 structured modules, hands-on code labs, design-token preset reference table, self-assessment quiz, and instructor answer key |
| 30 | [`30_full_capability_compendium.py`](30_full_capability_compendium.py) | Full-Surface Reference | **7-page, 6-section compendium** hitting **Letter Portrait, A4 Landscape, US Legal Portrait (48-row multi-page table), Tabloid `11"×17"` Landscape (10-col matrix), and Continuous break**, 6 charts/cards, nested table, CJK, hyperlinks, comments, and live `audit()`/`validate_document()` gates |

## Build all 30 documents

```bash
python examples/real_world/build_all.py                # build & validate all 30 into _out/
python examples/real_world/build_all.py 01 17 24 30    # build selected scripts only
python examples/real_world/build_all.py --review       # also generate review bundles
python examples/real_world/build_all.py --verify-only  # validate in temp dir without writing _out/
```

## Build a single document

Each script also runs standalone and saves its `.docx` into `examples/real_world/_out/`:

```bash
python examples/real_world/01_quarterly_board_report.py
python examples/real_world/24_yaml_board_deck_brief.py
python examples/real_world/30_full_capability_compendium.py
```

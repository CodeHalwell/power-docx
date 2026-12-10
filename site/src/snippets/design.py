from power_docx.design import DesignTokens, add_callout, report

# Start from a Word-tuned preset (or from_seed) and set the brand.
tokens = DesignTokens.from_preset("corporate_navy").with_overrides(
    {"palette.primary": "#1D4ED8", "typography.body.size": 10.5}
)
assert tokens.validate_contrast(min_contrast=4.5) == []  # WCAG AA
assert tokens.validate_color_blindness("deuteranopia") == []

# Recipes are lint-clean skeletons: styles, theme1.xml, cover, footer.
doc = report(
    title="Q4 Platform Review",
    subtitle="Reliability, cost and roadmap",
    key_metrics=[("Uptime", "99.98%"), ("p99 latency", "182 ms")],
    tokens=tokens,
)
doc.add_heading("Highlights", level=1)
add_callout(
    doc, "No customer-facing incidents.", tone="success", tokens=tokens
)
doc.save("review.docx")

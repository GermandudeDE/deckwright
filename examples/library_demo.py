"""Direct library use — when the calling program *is* the agent.

The JSON spec layer (see demo_spec.json and spec.py) is the usual entry
point; DeckBuilder is the same power with code instead of dicts.
"""

from deckwright import DeckBuilder

b = DeckBuilder(theme="signal", footer="Platform review · Q3")
b.title_slide("Q3 platform review", "Generated from the runbook, one call per slide",
              kicker="OPS")
b.kpi_slide("Fleet this quarter", [
    {"value": "99.97%", "label": "uptime", "delta": "+0.04"},
    {"value": "1.2s", "label": "p99 latency", "delta": "-0.3"},
])
b.chart_slide("Traffic", "column", categories=["Jul", "Aug", "Sep"],
              series=[{"name": "Requests (M)", "values": [42, 51, 63]}],
              value_suffix="M",
              takeaways=["Growth accelerating since the cache change"])
b.split_image_slide("New Frankfurt region", [
    "Live since Aug 14",
    "P99 within 5% of US-East",
], {"query": "data center servers", "source": "wikimedia",
    "fallback": "placeholder"})
b.end_slide("Questions?", "#platform-review")

b.save("examples/platform_review.pptx")
print("built", b.slide_count, "slides -> examples/platform_review.pptx")

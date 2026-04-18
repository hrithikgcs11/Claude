"""Smoke-test a deck with every slide kind to verify the builder works end-to-end."""

from __future__ import annotations

from pathlib import Path

from ppt_builder import Deck


def build_demo(out_path: Path) -> Path:
    deck = Deck(
        title="PPT Builder \u2014 All slide types",
        subtitle="Smoke-test deck",
        client="Internal",
        author="PPT Builder",
        date="April 2026",
        theme="consulting",
    )
    deck.cover()
    deck.agenda([
        "Structural slides",
        "Content slides",
        "Data slides",
        "Diagram slides",
        "Planning slides",
    ])

    deck.section_divider("Structural slides", number=1, subtitle="Cover, agenda, dividers, closing")

    deck.content(
        title="Content slide with bullets and key message",
        eyebrow="Section",
        key_message="This is the single sentence the executive should remember from the slide.",
        bullets=[
            "First supporting point explaining the message",
            "Second supporting point with a quantified insight \u2014 e.g. 23% uplift",
            "Third supporting point, usually an implication or action",
        ],
    )

    deck.two_column(
        title="Two-column layout",
        key_message="Compare two things side by side \u2014 in/out of scope, pros/cons, done/next.",
        left={"title": "Completed", "bullets": ["Item A", "Item B", "Item C"]},
        right={"title": "In progress", "bullets": ["Item D", "Item E", "Item F"]},
    )

    deck.three_column(
        title="Three-column layout",
        columns=[
            {"title": "Discover", "bullets": ["Interviews", "Data pull", "Benchmarks"]},
            {"title": "Design", "bullets": ["Hypotheses", "Options", "Sign-off"]},
            {"title": "Deliver", "bullets": ["Pilot", "Scale", "Sustain"]},
        ],
    )

    deck.kpi_dashboard(
        title="KPI dashboard",
        kpis=[
            {"label": "Revenue growth", "value": "+14%", "sub": "vs. last year"},
            {"label": "Cost reduction", "value": "$42M", "sub": "annualized"},
            {"label": "NPS", "value": "68", "sub": "+12 vs. baseline"},
            {"label": "Time to value", "value": "8 mo", "sub": "payback"},
        ],
        commentary=[
            "Growth driven by two product launches",
            "Cost savings from procurement consolidation",
        ],
    )

    deck.table(
        title="Data table",
        headers=["Initiative", "Owner", "Timing", "Impact"],
        rows=[
            ["Shared services", "CFO", "Q2", "$18M"],
            ["Procurement consolidation", "CPO", "Q2-Q3", "$15M"],
            ["Plant footprint", "COO", "Q3-Q4", "$9M"],
        ],
        key_message="Prioritized based on impact and feasibility; ordered by execution sequence.",
    )

    deck.quote(
        title="Voice of the customer",
        quote="Service is everything to us. If we lose one day, we lose the trust we spent ten years building.",
        attribution="VP Operations, Top-5 customer",
    )

    deck.section_divider("Diagram slides", number=2, subtitle="Flows, matrices, SWOT, pyramids, funnels")

    deck.process_flow(
        title="Process flow",
        key_message="Five sequential phases with clear decision gates between each.",
        steps=[
            {"title": "Diagnose", "sub": "Wk 1-3"},
            {"title": "Design", "sub": "Wk 4-8"},
            {"title": "Pilot", "sub": "Wk 9-14"},
            {"title": "Scale", "sub": "Wk 15-22"},
            {"title": "Sustain", "sub": "Wk 23-26"},
        ],
    )

    deck.matrix_2x2(
        title="2x2 prioritization matrix",
        x_axis="Impact \u2192",
        y_axis="Feasibility \u2191",
        quadrants=[
            {"title": "Do now", "items": ["Initiative A", "Initiative B"]},
            {"title": "Priority but hard", "items": ["Initiative C"]},
            {"title": "Quick wins", "items": ["Initiative D", "Initiative E"]},
            {"title": "Deprioritize", "items": ["Initiative F"]},
        ],
    )

    deck.swot(
        title="SWOT analysis",
        strengths=["Strong brand", "Loyal base", "Healthy balance sheet"],
        weaknesses=["Legacy IT", "Slow decision making"],
        opportunities=["Digital channels", "Adjacent segments"],
        threats=["New entrants", "Margin pressure"],
    )

    deck.timeline(
        title="Program timeline",
        milestones=[
            {"date": "Wk 3", "title": "Diagnostic", "detail": "Sized opportunity"},
            {"date": "Wk 8", "title": "Design sign-off", "detail": "Operating model"},
            {"date": "Wk 14", "title": "Pilot go-live", "detail": "2 sites"},
            {"date": "Wk 22", "title": "Scale decision", "detail": "Full rollout"},
        ],
    )

    deck.pyramid(
        title="Value hierarchy",
        tiers=[
            {"label": "Vision", "detail": "Market-leading operations"},
            {"label": "Strategy", "detail": "Focus on productivity & service"},
            {"label": "Initiatives", "detail": "10 prioritized programs"},
            {"label": "KPIs", "detail": "Weekly operating rhythm"},
        ],
    )

    deck.funnel(
        title="Opportunity funnel",
        stages=[
            {"label": "Identified opportunities", "value": "180"},
            {"label": "Qualified", "value": "85"},
            {"label": "Prioritized", "value": "32"},
            {"label": "In execution", "value": "18"},
        ],
    )

    deck.raci(
        title="RACI matrix",
        activities=["Define scope", "Approve design", "Run pilot", "Report to board"],
        roles=["Sponsor", "EM", "Ops VP", "PMO"],
        assignments=[
            ["A", "R", "C", "I"],
            ["A", "R", "C", "I"],
            ["A", "C", "R", "I"],
            ["A", "R", "I", "R"],
        ],
    )

    deck.venn(
        title="Sweet spot: where we win",
        labels=["Client need", "Our capability", "Margin"],
    )

    deck.gantt(
        title="Workplan (Gantt view)",
        weeks=16,
        key_message="PMO runs end-to-end; value delivery begins in Pilot (Wk 7).",
        phases=[
            {"name": "Diagnose", "owner": "Joint team", "start_week": 1, "duration_weeks": 3},
            {"name": "Design", "owner": "Consulting", "start_week": 4, "duration_weeks": 3, "milestone": "Sign-off"},
            {"name": "Pilot", "owner": "Ops", "start_week": 7, "duration_weeks": 5, "milestone": "Go-live"},
            {"name": "Scale", "owner": "Ops leadership", "start_week": 11, "duration_weeks": 6},
            {"name": "PMO", "owner": "PMO", "start_week": 1, "duration_weeks": 16},
        ],
    )

    deck.roadmap(
        title="3-year roadmap by workstream",
        phases=["Year 1", "Year 2", "Year 3"],
        lanes=[
            {"title": "Productivity", "items": [
                {"phase_index": 0, "label": "Pilot 3 sites"},
                {"phase_index": 1, "label": "Scale to 11 sites"},
                {"phase_index": 2, "label": "Continuous improvement"},
            ]},
            {"title": "Network", "items": [
                {"phase_index": 0, "label": "Carrier renegotiation"},
                {"phase_index": 1, "label": "Lane optimization"},
            ]},
            {"title": "Capability", "items": [
                {"phase_index": 0, "label": "CoE build"},
                {"phase_index": 1, "label": "Role ladder"},
                {"phase_index": 2, "label": "Internal academy"},
            ]},
        ],
    )

    deck.closing(message="Thank you", contact="team@consulting.example")
    return deck.save(out_path)


if __name__ == "__main__":
    out = build_demo(Path(__file__).resolve().parent.parent / "out" / "demo_all_slides.pptx")
    print(f"Wrote {out}")

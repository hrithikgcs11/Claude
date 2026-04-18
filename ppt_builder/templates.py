"""Opinionated deck templates for kickoff, proposal, and status decks.

Each template expects a Python dict with the fields it needs. Missing fields
are silently skipped so the templates degrade gracefully when you only have
partial information.

The templates assemble standard consulting sections — Objective, Scope,
Background, Approach, Timeline, Team / Governance, Outcomes, Risks, Next Steps —
and call into Deck for rendering.
"""

from __future__ import annotations

from typing import Optional

from .builder import Deck


# ----------------------------------------------------------------------
# Kickoff deck
# ----------------------------------------------------------------------
def build_kickoff(spec: dict, *, theme: str = "consulting") -> Deck:
    meta = spec.get("meta", {})
    deck = Deck(
        title=meta.get("title", "Project Kickoff"),
        subtitle=meta.get("subtitle", "Kick-off meeting"),
        client=meta.get("client", ""),
        author=meta.get("author", ""),
        date=meta.get("date", ""),
        theme=theme,
        footer=meta.get("footer"),
    )
    deck.cover()

    agenda_items = spec.get("agenda") or [
        "Context & objectives",
        "Scope & deliverables",
        "Approach & workplan",
        "Team & governance",
        "Timeline & milestones",
        "Ways of working",
        "Next steps",
    ]
    deck.agenda(agenda_items)

    section_no = 1
    if "context" in spec:
        deck.section_divider("Context", number=section_no)
        section_no += 1
        ctx = spec["context"]
        if isinstance(ctx, dict):
            deck.content(
                title=ctx.get("title", "Situation & ambition"),
                key_message=ctx.get("key_message"),
                bullets=ctx.get("bullets"),
                body=ctx.get("body"),
            )
        else:
            deck.content(title="Situation & ambition", body=str(ctx))

    if "objective" in spec:
        deck.section_divider("Objective", number=section_no)
        section_no += 1
        obj = spec["objective"]
        deck.content(
            title=obj.get("title", "Engagement objective"),
            key_message=obj.get("key_message"),
            bullets=obj.get("bullets"),
            body=obj.get("body"),
        )
        if obj.get("success_metrics"):
            deck.kpi_dashboard(
                title="Success metrics",
                kpis=obj["success_metrics"],
                commentary=obj.get("success_commentary"),
            )

    if "scope" in spec:
        deck.section_divider("Scope", number=section_no)
        section_no += 1
        sc = spec["scope"]
        deck.two_column(
            title=sc.get("title", "In-scope vs. out-of-scope"),
            key_message=sc.get("key_message"),
            left={"title": "In scope", "bullets": sc.get("in_scope", [])},
            right={"title": "Out of scope", "bullets": sc.get("out_of_scope", [])},
        )
        if sc.get("deliverables"):
            deck.content(
                title="Deliverables",
                key_message=sc.get("deliverables_key_message"),
                bullets=sc["deliverables"],
            )

    if "background" in spec:
        bg = spec["background"]
        deck.section_divider("Background & information", number=section_no)
        section_no += 1
        if bg.get("bullets") or bg.get("body"):
            deck.content(
                title=bg.get("title", "What we know today"),
                key_message=bg.get("key_message"),
                bullets=bg.get("bullets"),
                body=bg.get("body"),
            )
        if bg.get("facts_table"):
            ft = bg["facts_table"]
            deck.table(
                title=ft.get("title", "Key facts"),
                headers=ft.get("headers", []),
                rows=ft.get("rows", []),
                key_message=ft.get("key_message"),
            )

    if "approach" in spec:
        deck.section_divider("Approach", number=section_no)
        section_no += 1
        ap = spec["approach"]
        if ap.get("phases"):
            deck.process_flow(
                title=ap.get("title", "Our approach"),
                key_message=ap.get("key_message"),
                steps=ap["phases"],
            )
        for wp in ap.get("workstreams", []):
            deck.content(
                title=wp.get("title", "Workstream"),
                eyebrow=wp.get("eyebrow"),
                key_message=wp.get("key_message"),
                bullets=wp.get("bullets"),
            )

    if "timeline" in spec:
        deck.section_divider("Timeline", number=section_no)
        section_no += 1
        tl = spec["timeline"]
        if tl.get("milestones"):
            deck.timeline(title=tl.get("title", "Milestones"), milestones=tl["milestones"])
        if tl.get("gantt"):
            g = tl["gantt"]
            deck.gantt(
                title=g.get("title", "Workplan"),
                phases=g.get("phases", []),
                weeks=g.get("weeks", 12),
                key_message=g.get("key_message"),
            )

    if "team" in spec:
        deck.section_divider("Team & governance", number=section_no)
        section_no += 1
        tm = spec["team"]
        if tm.get("members"):
            deck.table(
                title=tm.get("title", "Core team"),
                headers=tm.get("headers", ["Name", "Role", "Responsibility"]),
                rows=tm["members"],
            )
        if tm.get("raci"):
            r = tm["raci"]
            deck.raci(
                title=r.get("title", "RACI"),
                activities=r.get("activities", []),
                roles=r.get("roles", []),
                assignments=r.get("assignments", []),
            )
        if tm.get("governance"):
            gv = tm["governance"]
            deck.content(
                title=gv.get("title", "Governance cadence"),
                key_message=gv.get("key_message"),
                bullets=gv.get("bullets"),
            )

    if "outcomes" in spec:
        deck.section_divider("Expected outcomes", number=section_no)
        section_no += 1
        oc = spec["outcomes"]
        deck.content(
            title=oc.get("title", "What success looks like"),
            key_message=oc.get("key_message"),
            bullets=oc.get("bullets"),
        )
        if oc.get("kpis"):
            deck.kpi_dashboard(
                title=oc.get("kpi_title", "Target impact"),
                kpis=oc["kpis"],
                commentary=oc.get("commentary"),
            )

    if "risks" in spec:
        rk = spec["risks"]
        deck.table(
            title=rk.get("title", "Risks & mitigations"),
            headers=rk.get("headers", ["Risk", "Likelihood", "Impact", "Mitigation"]),
            rows=rk.get("rows", []),
            key_message=rk.get("key_message"),
        )

    if "next_steps" in spec:
        ns = spec["next_steps"]
        deck.content(
            title=ns.get("title", "Next steps"),
            key_message=ns.get("key_message"),
            bullets=ns.get("bullets", []),
        )

    deck.closing(message=meta.get("closing_message", "Let's get started"),
                 contact=meta.get("contact"))
    return deck


# ----------------------------------------------------------------------
# Proposal deck
# ----------------------------------------------------------------------
def build_proposal(spec: dict, *, theme: str = "consulting") -> Deck:
    meta = spec.get("meta", {})
    deck = Deck(
        title=meta.get("title", "Proposal"),
        subtitle=meta.get("subtitle", "Engagement proposal"),
        client=meta.get("client", ""),
        author=meta.get("author", ""),
        date=meta.get("date", ""),
        theme=theme,
        footer=meta.get("footer"),
    )
    deck.cover()

    deck.agenda(spec.get("agenda") or [
        "Understanding of the situation",
        "Objective & value at stake",
        "Proposed scope & approach",
        "Team & credentials",
        "Timeline & commercials",
        "Expected outcomes",
        "Next steps",
    ])

    section_no = 1
    if "situation" in spec:
        deck.section_divider("Our understanding", number=section_no)
        section_no += 1
        s = spec["situation"]
        deck.content(
            title=s.get("title", "Situation"),
            key_message=s.get("key_message"),
            bullets=s.get("bullets"),
            body=s.get("body"),
        )
        if s.get("swot"):
            sw = s["swot"]
            deck.swot(
                title=sw.get("title", "Strategic context"),
                strengths=sw.get("strengths", []),
                weaknesses=sw.get("weaknesses", []),
                opportunities=sw.get("opportunities", []),
                threats=sw.get("threats", []),
            )

    if "objective" in spec:
        deck.section_divider("Objective & value at stake", number=section_no)
        section_no += 1
        o = spec["objective"]
        deck.content(
            title=o.get("title", "Objective"),
            key_message=o.get("key_message"),
            bullets=o.get("bullets"),
        )
        if o.get("value_kpis"):
            deck.kpi_dashboard(
                title=o.get("value_title", "Value at stake"),
                kpis=o["value_kpis"],
                commentary=o.get("commentary"),
            )

    if "scope" in spec:
        deck.section_divider("Scope", number=section_no)
        section_no += 1
        sc = spec["scope"]
        deck.two_column(
            title=sc.get("title", "Scope"),
            key_message=sc.get("key_message"),
            left={"title": "In scope", "bullets": sc.get("in_scope", [])},
            right={"title": "Out of scope", "bullets": sc.get("out_of_scope", [])},
        )
        if sc.get("deliverables"):
            deck.content(
                title="Deliverables",
                key_message=sc.get("deliverables_key_message"),
                bullets=sc["deliverables"],
            )

    if "approach" in spec:
        deck.section_divider("Approach", number=section_no)
        section_no += 1
        a = spec["approach"]
        if a.get("phases"):
            deck.process_flow(
                title=a.get("title", "Phased approach"),
                key_message=a.get("key_message"),
                steps=a["phases"],
            )
        if a.get("principles"):
            deck.content(
                title=a.get("principles_title", "Guiding principles"),
                bullets=a["principles"],
            )
        if a.get("matrix"):
            m = a["matrix"]
            deck.matrix_2x2(
                title=m.get("title", "Prioritization matrix"),
                x_axis=m.get("x_axis", "Impact \u2192"),
                y_axis=m.get("y_axis", "Effort \u2191"),
                quadrants=m.get("quadrants", []),
            )

    if "team" in spec:
        deck.section_divider("Team & credentials", number=section_no)
        section_no += 1
        tm = spec["team"]
        if tm.get("members"):
            deck.table(
                title=tm.get("title", "Proposed team"),
                headers=tm.get("headers", ["Name", "Role", "Experience"]),
                rows=tm["members"],
            )
        for cred in tm.get("credentials", []):
            deck.content(
                title=cred.get("title", "Relevant experience"),
                eyebrow=cred.get("eyebrow"),
                key_message=cred.get("key_message"),
                bullets=cred.get("bullets"),
            )

    if "timeline" in spec:
        tl = spec["timeline"]
        deck.section_divider("Timeline & commercials", number=section_no)
        section_no += 1
        if tl.get("milestones"):
            deck.timeline(title=tl.get("title", "Timeline"), milestones=tl["milestones"])
        if tl.get("gantt"):
            g = tl["gantt"]
            deck.gantt(
                title=g.get("title", "Workplan"),
                phases=g.get("phases", []),
                weeks=g.get("weeks", 12),
                key_message=g.get("key_message"),
            )

    if "commercials" in spec:
        cm = spec["commercials"]
        deck.table(
            title=cm.get("title", "Commercials"),
            headers=cm.get("headers", ["Phase", "Duration", "Effort", "Investment"]),
            rows=cm.get("rows", []),
            key_message=cm.get("key_message"),
        )

    if "outcomes" in spec:
        deck.section_divider("Expected outcomes", number=section_no)
        section_no += 1
        oc = spec["outcomes"]
        deck.content(
            title=oc.get("title", "Outcomes"),
            key_message=oc.get("key_message"),
            bullets=oc.get("bullets"),
        )
        if oc.get("kpis"):
            deck.kpi_dashboard(
                title=oc.get("kpi_title", "Target impact"),
                kpis=oc["kpis"],
                commentary=oc.get("commentary"),
            )

    if "next_steps" in spec:
        ns = spec["next_steps"]
        deck.content(
            title=ns.get("title", "Next steps"),
            key_message=ns.get("key_message"),
            bullets=ns.get("bullets", []),
        )

    deck.closing(message=meta.get("closing_message", "We look forward to partnering with you"),
                 contact=meta.get("contact"))
    return deck


# ----------------------------------------------------------------------
# Status update deck
# ----------------------------------------------------------------------
def build_status(spec: dict, *, theme: str = "consulting") -> Deck:
    meta = spec.get("meta", {})
    deck = Deck(
        title=meta.get("title", "Status update"),
        subtitle=meta.get("subtitle", "Weekly status"),
        client=meta.get("client", ""),
        author=meta.get("author", ""),
        date=meta.get("date", ""),
        theme=theme,
        footer=meta.get("footer"),
    )
    deck.cover()

    deck.agenda(spec.get("agenda") or [
        "Executive summary",
        "Progress vs. plan",
        "KPIs & outcomes",
        "Risks, issues & decisions",
        "Next period",
    ])

    section_no = 1
    if "exec_summary" in spec:
        es = spec["exec_summary"]
        deck.content(
            title=es.get("title", "Executive summary"),
            eyebrow=es.get("eyebrow"),
            key_message=es.get("key_message"),
            bullets=es.get("bullets"),
        )

    if "rag" in spec:
        r = spec["rag"]
        deck.table(
            title=r.get("title", "RAG status by workstream"),
            headers=r.get("headers", ["Workstream", "Status", "Commentary"]),
            rows=r.get("rows", []),
            key_message=r.get("key_message"),
        )

    if "kpis" in spec:
        k = spec["kpis"]
        deck.kpi_dashboard(
            title=k.get("title", "Key metrics"),
            kpis=k.get("items", []),
            commentary=k.get("commentary"),
        )

    if "progress" in spec:
        pr = spec["progress"]
        deck.two_column(
            title=pr.get("title", "Progress this period"),
            key_message=pr.get("key_message"),
            left={"title": pr.get("done_title", "Completed"), "bullets": pr.get("done", [])},
            right={"title": pr.get("next_title", "In progress / next"), "bullets": pr.get("next", [])},
        )

    if "timeline" in spec:
        tl = spec["timeline"]
        if tl.get("milestones"):
            deck.timeline(title=tl.get("title", "Milestones"), milestones=tl["milestones"])
        if tl.get("gantt"):
            g = tl["gantt"]
            deck.gantt(
                title=g.get("title", "Plan view"),
                phases=g.get("phases", []),
                weeks=g.get("weeks", 12),
                key_message=g.get("key_message"),
            )

    if "risks" in spec:
        rk = spec["risks"]
        deck.table(
            title=rk.get("title", "Risks, issues & decisions needed"),
            headers=rk.get("headers", ["Item", "Type", "Owner", "Action / decision"]),
            rows=rk.get("rows", []),
            key_message=rk.get("key_message"),
        )

    if "decisions" in spec:
        dc = spec["decisions"]
        deck.content(
            title=dc.get("title", "Decisions needed"),
            key_message=dc.get("key_message"),
            bullets=dc.get("bullets", []),
        )

    if "next_steps" in spec:
        ns = spec["next_steps"]
        deck.content(
            title=ns.get("title", "Next period plan"),
            key_message=ns.get("key_message"),
            bullets=ns.get("bullets", []),
        )

    deck.closing(message=meta.get("closing_message", "Questions & discussion"),
                 contact=meta.get("contact"))
    return deck


TEMPLATES = {
    "kickoff": build_kickoff,
    "proposal": build_proposal,
    "status": build_status,
}


def build_from_spec(spec: dict, *, theme: Optional[str] = None) -> Deck:
    kind = spec.get("type") or spec.get("template") or "kickoff"
    if kind not in TEMPLATES:
        raise ValueError(f"Unknown template '{kind}'. Known: {sorted(TEMPLATES)}")
    theme_name = theme or spec.get("theme") or "consulting"
    return TEMPLATES[kind](spec, theme=theme_name)

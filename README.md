# PPT Builder — Consulting Deck Generator

A Python library and CLI that builds consulting-style PowerPoint decks —
**kickoff decks, proposals, and status updates** — with the standard sections
you need: **Objective, Scope, Information, Approach, and Outcomes**. It
produces cover slides, dividers, content slides, data tables, KPI dashboards,
and a broad set of diagrams (process flows, 2×2 matrices, SWOT, timelines,
pyramids, funnels, RACI, Venn, Gantt, roadmaps).

It's designed for the way a consultant actually works: you describe the
problem and the key points; the builder plans the layout and produces a
polished `.pptx` you can hand to a client and edit further in PowerPoint.

## How it's meant to be used with Claude

1. **You** tell Claude the problem, client, and what you want to include.
2. **Claude** drafts a JSON spec (or calls the Python API directly) — picking
   the right slide kinds, writing the key messages, structuring bullets,
   sizing the diagrams, and populating tables.
3. **Claude** runs the builder to produce a `.pptx`, then iterates with you
   on wording, layout, and missing sections.

You edit the spec or the final deck — both are plain artefacts.

## Install

```bash
pip install -r requirements.txt
```

Requires Python 3.9+.

## Quick start — CLI

```bash
# Generate from an example spec
python -m ppt_builder examples/kickoff_example.json    -o out/kickoff.pptx
python -m ppt_builder examples/proposal_example.json   -o out/proposal.pptx
python -m ppt_builder examples/status_example.json     -o out/status.pptx
python -m ppt_builder examples/single_slide_example.json -o out/custom.pptx --theme navy
```

## Quick start — Python API

```python
from ppt_builder import Deck

deck = Deck(
    title="Operational Excellence Program",
    subtitle="Kick-off",
    client="Meridian Logistics",
    author="Strategy & Ops",
    date="April 2026",
    theme="navy",
)

deck.cover()
deck.agenda(["Context", "Objective", "Scope", "Approach", "Outcomes", "Next steps"])

deck.section_divider("Objective", number=1)
deck.content(
    title="Engagement objective",
    key_message="Deliver 20% cost reduction while restoring service to 96%+.",
    bullets=[
        "Diagnose root causes across the network",
        "Redesign fulfillment, inbound, last-mile",
        "Install a performance management system",
    ],
)

deck.process_flow(
    title="Our 4-phase approach",
    steps=[
        {"title": "1. Diagnose", "sub": "Wk 1-3"},
        {"title": "2. Design",   "sub": "Wk 4-8"},
        {"title": "3. Pilot",    "sub": "Wk 9-16"},
        {"title": "4. Scale",    "sub": "Wk 17-26"},
    ],
)

deck.kpi_dashboard(
    title="Target impact",
    kpis=[
        {"label": "Run-rate savings", "value": "$45M", "sub": "annualized"},
        {"label": "OTD", "value": "96%+", "sub": "sustained"},
        {"label": "Payback", "value": "8 mo", "sub": "cumulative"},
    ],
)

deck.closing(message="Let's get started", contact="team@consulting.example")
deck.save("out/kickoff.pptx")
```

## Deck templates

Three opinionated templates wire together the standard sections for you.
You just populate a spec dict.

| Template   | Sections                                                                 |
| ---------- | ------------------------------------------------------------------------ |
| `kickoff`  | Context · Objective · Scope · Background · Approach · Timeline · Team & RACI · Outcomes · Risks · Next steps |
| `proposal` | Situation (+SWOT) · Objective & value · Scope · Approach (+2×2) · Team & credentials · Timeline · Commercials · Outcomes · Next steps |
| `status`   | Exec summary · RAG by workstream · KPIs · Progress (done / next) · Timeline · Risks & decisions · Next period |

See `examples/*.json` for complete spec files.

Call from Python:

```python
from ppt_builder.templates import build_from_spec
import json

spec = json.loads(open("examples/kickoff_example.json").read())
deck = build_from_spec(spec)
deck.save("out/kickoff.pptx")
```

## Slide kinds (for custom decks)

Use `type: "custom"` and list slides explicitly.

| Kind            | What it renders                                              |
| --------------- | ------------------------------------------------------------ |
| `cover`         | Full-bleed title slide with client, subtitle, date, author   |
| `agenda`        | Numbered agenda                                              |
| `section`       | Section divider with number                                  |
| `content`       | Title + bullets or body, optional eyebrow & key-message bar  |
| `two_column`    | Two-panel layout (e.g. in/out of scope, done/next)           |
| `three_column`  | Three-panel layout (e.g. phases, pillars)                    |
| `table`         | Styled table with header row, zebra rows                     |
| `kpi`           | KPI cards + optional commentary bullets                      |
| `quote`         | Pull-quote with attribution                                  |
| `process_flow`  | Chevron process flow                                         |
| `matrix_2x2`    | 2×2 prioritization matrix                                    |
| `swot`          | SWOT four-quadrant                                           |
| `timeline`      | Milestone timeline with alternating labels                   |
| `pyramid`       | Hierarchy pyramid                                            |
| `funnel`        | Funnel with stage labels and values                          |
| `raci`          | RACI matrix table                                            |
| `venn`          | 2- or 3-circle Venn                                          |
| `gantt`         | Week-grid Gantt chart                                        |
| `roadmap`       | Swimlane roadmap by phase                                    |
| `closing`       | Thank-you / Q&A slide                                        |

## Themes

Four built-in themes:

| Theme         | Feel                                                   |
| ------------- | ------------------------------------------------------ |
| `consulting`  | Default — deep blue + orange accent (classic MBB)      |
| `navy`        | Corporate navy, cooler and more formal                 |
| `emerald`     | Green primary, amber accent — good for sustainability  |
| `mono`        | Black/grey with red accent — minimalist, editorial     |

Pass with `theme="navy"` to `Deck(...)` or via `--theme` on the CLI.

## Authoring a deck with Claude — suggested workflow

1. Tell Claude the context: client, industry, problem, what you want to cover.
2. Ask: *"Draft a kickoff spec for this. Include an objective, scope in/out,
   approach phases, timeline milestones, team, expected outcomes, and risks."*
3. Claude produces a JSON spec. Review & edit — this is where your judgement
   matters most.
4. Run `python -m ppt_builder spec.json -o deck.pptx`.
5. Open in PowerPoint, tweak copy, and re-run if you change the spec.

Because everything is a plain dict / JSON file, you can version-control specs
alongside client engagements and reuse sections across decks.

## Repo layout

```
ppt_builder/
  __init__.py       # Deck + theme exports
  __main__.py       # python -m ppt_builder
  builder.py        # Deck class and all slide methods
  themes.py         # Color palettes
  components.py     # Tables, callouts, KPI cards, columns, quote
  diagrams.py       # Process flow, 2x2, SWOT, timeline, pyramid, funnel, RACI, Venn, Gantt, roadmap
  templates.py      # kickoff / proposal / status templates
  cli.py            # argparse CLI
  _primitives.py    # Shape / text drawing helpers
examples/
  kickoff_example.json
  proposal_example.json
  status_example.json
  single_slide_example.json
  demo_all_slides.py   # Builds a deck with every slide kind
```

## Extending

- **New diagram?** Add a function in `diagrams.py`, wire a `Deck` method in
  `builder.py`, and register the kind in the `_KIND_DISPATCH` dict.
- **New theme?** Add an entry in `themes.THEMES` with primary/secondary/accent
  colors and chart palette.
- **New template?** Add a `build_xyz(spec)` function in `templates.py` and
  register it in `TEMPLATES`.

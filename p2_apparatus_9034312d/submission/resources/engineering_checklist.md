# Engineering checklist (read before writing route_spec.json)

The scripts check geometry, arrows, legend, exports and source ids. These points need a judgement only
you can make from the paper. Each one maps to a spec field.

## Apparatus (mode "apparatus")
- **Units**: draw only the units the source names. Keep the source's tags (T1, P1, V1, R1).
  Two units of the same type get different labels (Valve V1 / Valve V2); build rejects duplicate labels.
- **kind** picks the icon and fill: reservoir/tank, pump, valve, mixer, reactor, column/separator, filter,
  heater/cooler/light_source/power_supply (energy), sensor/detector/analyzer/controller/computer
  (information), collector/product, waste, component (generic).
- **Material path**: follow the medium from feed to product. Every arrow points downstream.
  A by-product or vent goes out as `flow: "waste"`, not as a dead end.
- **Energy**: a lamp, heater, power supply or cooler that acts on a unit points INTO that unit (`flow: "energy"`).
- **Information**: a sensor/detector signal goes TO the logger/controller. A control action going back to a
  pump is drawn only if the source says so; otherwise leave it out or mark it `certainty: "inferred"`.
- **Ports**: if the source names an inlet/outlet/jacket/vent, use `from_port`/`to_port`
  ("outlet", "inlet", "top", "bottom", "jacket", "vent"). They decide which side the connector uses.
- **Parameters**: `params` holds values with units exactly as written (0.50 mL/min, 450 nm, 75 psi).
  A value that is not in the cited span triggers VALUE_NOT_IN_SOURCE; do not round or convert.
- **Inset**: add one only when the source describes an internal structure (coil + LED + fan, electrode
  stack, chip channels). `focus` lists the overview unit(s) it magnifies; its nodes are the internal parts.
- **Recycle / return**: `role: "recycle"` (or "loop"/"return") and an `exit_condition` quoted from the source.

## Process (mode "process", direction "TB")
- One node per operation, in the order the source performs them. Number them (`no`) the way the
  source does; if the source does not number them, leave `no` empty and build numbers them in flow order.
- Parallel branches: two edges out of one step (fork) and two edges into the join step.
- Decisions: `kind: "decision"` with the question as label and labelled edges ("yes"/"no").
- Repeats: `role: "loop"` from the last repeated step back to the first, with
  `exit_condition` ("until OD600 = 0.6", "3 cycles"). No condition in the source:
  `"exit_condition": "source_unspecified"` (it is drawn as "not stated in source" and listed in uncertainty).
- Waste side outlets (`flow: "waste"`) for discarded supernatant, filtrate, off-gas.
- Times, temperatures and speeds go in `params` of the step.

## Roadmap (mode "roadmap", technical route)
- `phases[]` in time order (id, label, period, goal), each with a source (task line or span).
- Each node sits in one phase and one lane: kind goal / input / method / task / output / milestone / deliverable.
- Pattern per phase: input -> method -> output; a milestone closes a phase.
- `flow: "dependency"` edges go from an output to the method that needs it, usually in a later phase.
  An edge back to an earlier phase must be `role: "feedback"`.
- Keep labels short (<= 14 CJK characters / 40 Latin characters); details go in `params`.

## Certainty and uncertainty
- `certainty: "inferred"` = drawn dashed with "?" and listed in result.json uncertainty. Use it
  only for links the figure needs that the source implies but does not state.
- Every gap goes into `uncertainty[]` as `{"item": ..., "type": ..., "reason": ..., "source": ...}`; result.json
  reports the three types separately from runtime failures. Never fill a gap with a typical value.
  - `"type": "missing"`: the source is silent (no flow rate, no pump model). Leave the value out of the label.
  - `"type": "ambiguous"`: the text allows two readings (which vessel "it" refers to, whether a line returns
    to the reservoir). Draw the reading the text supports best, mark that element `certainty: "inferred"`.
  - `"type": "conflict"`: two passages disagree (5 vs 10 mL/min, inlet on top vs bottom). Draw the value of
    the Methods/Experimental section, cite both spans in `source`, and name both values in `reason`.

## Third-party SVG edits (edit.mode "inplace")
- Use the `text`/`conn` lines printed by prepare.py: selectors `{"text": ..., "index": n}`,
  `{"tag": "path", "stroke": "#hex", "index": n}` or `{"id": ...}`.
- Allowed ops: relabel, recolor, restyle, set_font, set_attr, delete, reverse_arrow (alias flip_flow),
  add_label / add_callout. The topology guard rejects any change to an element the selector did not target.

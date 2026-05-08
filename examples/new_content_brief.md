# Editable PPTX agent pilot
The pilot proves an agent can read an arbitrary PowerPoint deck, infer its structure, and produce a new editable PPTX without manual PowerPoint cleanup.
- Preserve coordinates, hierarchy, typography, and slide count
- Replace text content through deterministic layout slots
- Keep native PowerPoint objects instead of flattening to images
- Produce JSON artifacts and validation reports for review

# Extraction and structure
The extractor records slide size, shape IDs, names, coordinates, z-order, placeholder metadata, visual styles, paragraphs, runs, and inferred roles.
- 100% of slides are traversed in source order
- 4 role signals are combined: placeholder, position, font size, and density
- JSON output makes the agent inspectable before generation
- Unknown visual objects are preserved rather than guessed

# Mapping and generation
The mapper compacts new source content into the available text containers while respecting the original visual hierarchy and text capacity.
- 0 manual edits are required after the pipeline runs
- 3 repair paths are supported: trim content, reduce lines, or preserve source visual
- Output text is written into native PPTX XML text bodies
- Existing masters, fills, lines, charts, images, and shape coordinates remain intact

# Validation gates
The validator blocks submission when a generated deck loses editability, changes geometry, drops shapes, or leaves mapped text unchanged.
- 11 validation gates run before the deck is accepted
- 94% or better layout fidelity is expected for normal text rewrites
- The report separates blocking failures from non-blocking warnings
- The package is reproducible from a single CLI command

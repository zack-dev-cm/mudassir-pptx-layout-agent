# Validation Report

Generated at UTC: 2026-05-08T03:47:07.590996+00:00
Overall status: PASS

## Gates

- PASS: output_exists - /Users/zack/Documents/GitHub/upwork_management/test_tasks/mudassir_pptx_agent_2026-05-08/subagent_review/outputs/mudassir_screening_mapped_deck.pptx
- PASS: pptx_openable - Both source and generated PPTX open through python-pptx.
- PASS: slide_count_preserved - source=4 output=4
- PASS: slide_size_preserved - source=(12191695,6858000) output=(12191695,6858000)
- PASS: shape_inventory_preserved - missing=0 extra=0 source_shapes=67 output_shapes=67
- PASS: coordinates_preserved - geometry drift count=0
- PASS: typography_preserved - font profile drift count=0
- PASS: mapped_text_written - mismatches=0
- PASS: substantive_text_changed - unchanged mapped shapes=0
- PASS: not_flattened_to_images - No slide is represented as a single full-slide picture.
- PASS: editable_text_present - editable text shapes=45

## Warnings

- None

## Blocking Issues

- None

## Submit Readiness Notes

- The generated deck is built by editing native PPTX XML text runs in a copied deck, not by rasterizing slides.
- Shape inventory, coordinates, slide size, and font profiles are validation gates.
- The agent processes every slide and every text shape discovered in the source deck; it is not tied to a single slide index.

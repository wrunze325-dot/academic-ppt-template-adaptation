# Minimal synthetic interface example

This example describes fictitious instrumentation purely to demonstrate field mapping. It is not an official case.

Input folder: case.json, target-template.pptx (an actual native template), source.txt. case.json includes case_id "DEMO" and target_template "target-template.pptx"; source.txt line 1 says "The simulated gauge recorded 2.0 kPa at steady state." The template must have a compatible genuine text/content layout. Inspect its available native layouts before picking one.

Plan excerpt (standalone JSON):

    {
      "slides": [{
        "title": "Simulated steady-state reading",
        "bullets": ["The simulated gauge recorded 2.0 kPa at steady state."],
        "notes": "Demonstrate the interface and emphasize that this is a synthetic reading.",
        "evidence": [{
          "file": "source.txt",
          "line": 1,
          "quote": "The simulated gauge recorded 2.0 kPa at steady state.",
          "claim": "The simulated gauge recorded 2.0 kPa at steady state.",
          "uncertainty": "Synthetic test, no real experiment."
        }]
      }]
    }

For a layout-only migration provide the actual starting_deck in case.json and refer to its slides by source_slide in the plan. Prefer preserving content and notes; make deliberate edits explicit. Choose target layouts using their inspected unique names.

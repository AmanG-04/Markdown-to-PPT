# Project Guidelines

## Project Focus

- Build a Markdown to PPTX converter for the hackathon brief.
- Treat the PDFs in [Problem statement](Problem%20statement) as the source of truth:
  - [Hackathon Brief.pdf](Problem%20statement/Hackathon%20Brief.pdf)
  - [Guidelines To be followed.pdf](Problem%20statement/Guidelines%20To%20be%20followed.pdf)
  - [FAQ.pdf](Problem%20statement/FAQ.pdf)

## Output Requirements

- Accept `.md` input and generate a valid `.pptx` file.
- Use the provided Slide Master and sample layouts whenever they are available in the workspace.
- Aim for 10 to 15 slides by default, but preserve content coverage and storyline coherence over rigid slide counts.
- Add charts, tables, and infographics when the markdown contains data, comparisons, timelines, or other structured information.
- Keep slides visually clean: no walls of text, clear hierarchy, balanced spacing, and consistent styling.
- Ensure generated decks open successfully in Microsoft 365 PowerPoint, Google Slides, and LibreOffice Impress.

## Engineering Conventions

- Use a modular design with separate parsing, structure inference, layout selection, rendering, and export responsibilities.
- Prefer graceful fallbacks for irregular markdown, large inputs, or missing content blocks.
- Avoid copyrighted assets or commercial templates; use only provided or original assets.
- Organize generated files by source markdown and output deck when practical.
- Link to the problem statement PDFs instead of restating their content in other docs.

## Build and Test

- No build or test commands are defined yet.
- If implementation code is added, document setup, run, and validation commands in README.md and keep this file aligned with the repo.
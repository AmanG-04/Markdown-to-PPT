# Markdown to PPT

Deterministic Markdown to PowerPoint converter for the hackathon brief.

## What It Does

- Reads a `.md` file or a directory of `.md` files.
- Parses the markdown with `markdown-it-py` into a structured document model.
- Plans slides with LLM JSON planning only; the converter now requires an API provider.
- Renders a `.pptx` using `python-pptx`, with chart generation for numeric tables via `matplotlib` and `pandas`.
- Falls back to a generic presentation if no template is found.
- Validates the rendered deck with `markitdown` by extracting text back from the PPTX and checking coverage against the source markdown.

## Install

```bash
pip install -e .
```

## Run

Convert a single markdown file:

```bash
md2ppt "C:\Users\Aman\Downloads\ContentEZ\Sample Files\AI Bubble_ Detection, Prevention, and Investment Strategies\AI Bubble_ Detection, Prevention, and Investment Strategies.md" --template-dir "C:\Users\Aman\Downloads\ContentEZ\Slide Master"
```

By default, single-file output is written to the workspace `generated` folder.

Convert a folder of markdown files:

```bash
md2ppt "C:\Users\Aman\Downloads\ContentEZ\Test Cases" --output-dir "C:\Users\Aman\Downloads\ContentEZ\Generated" --template-dir "C:\Users\Aman\Downloads\ContentEZ\Slide Master"
```

If `--output-dir` is omitted, batch output also goes to the workspace `generated` folder.

## LLM Planning

Create a root `.env` file from `.env.example` and set the Gemini variables to enable the JSON planning step:

- `MD2PPT_LLM_PROVIDER=gemini`
- `GEMINI_API_KEY` or `GOOGLE_API_KEY`
- Optional: `MD2PPT_LLM_MODEL` and `MD2PPT_LLM_TIMEOUT` (`gemini-2.5-pro` is the default)

The CLI loads `.env` automatically at startup. If no provider is configured, conversion fails fast because there is no local fallback planner anymore.

## Project Layout

- `src/md2ppt/models.py`: document and slide data models.
- `src/md2ppt/parser.py`: markdown parsing and section extraction.
- `src/md2ppt/planning.py`: optional LLM JSON planning and plan validation.
- `src/md2ppt/planner.py`: deterministic slide planning.
- `src/md2ppt/semantic.py`: local semantic fallback summarization.
- `src/md2ppt/presentation.py`: PowerPoint rendering and template selection.
- `src/md2ppt/cli.py`: command-line entry point.
- `.env.example`: template for local LLM credentials and planner settings.

## Notes

- The sample decks in `ContentEZ` use a small reusable layout set and typically land around 11 slides.
- The implementation aims for the 10 to 15 slide target band and compresses dense sections when needed.
- The planner now requires structured JSON slide plans from an LLM.
- LLM slide plans are cached in `generated/plan-cache/` and automatically reused when the markdown file has not changed.
- Missing inputs, unreadable markdown, and render failures now surface as concise CLI errors.
- Successful runs also print a MarkItDown coverage summary to stderr so missing content is easier to spot.
- Batch conversions continue past bad files and report the failures at the end.
- Successful runs print the output path so the CLI is not silent.

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from dotenv import load_dotenv

from .errors import Md2PptError
from .parser import parse_markdown_file
from .planner import build_slide_specs
from .presentation import render_presentation
from .validation import validate_presentation_coverage


def main() -> int:
    load_dotenv()
    parser = argparse.ArgumentParser(description="Convert markdown to pptx")
    parser.add_argument("input", type=Path, help="Markdown file or a directory containing markdown files")
    parser.add_argument("-o", "--output", type=Path, help="Output pptx file for single-file conversion")
    parser.add_argument("--output-dir", type=Path, help="Output directory for batch conversion")
    parser.add_argument("--template-dir", type=Path, help="Directory containing template pptx files")
    args = parser.parse_args()

    try:
        failures = convert_path(args.input, args.output, args.output_dir, args.template_dir)
    except Md2PptError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Unexpected error: {exc}", file=sys.stderr)
        return 1

    if failures:
        print(f"Completed with {len(failures)} error(s).", file=sys.stderr)
        for failure in failures:
            print(failure, file=sys.stderr)
        return 1

    return 0


def convert_path(input_path: Path, output_path: Path | None = None, output_dir: Path | None = None, template_dir: Path | None = None) -> list[str]:
    failures: list[str] = []
    default_output_dir = Path.cwd() / "generated"

    if not input_path.exists():
        raise Md2PptError(f"Input path not found: {input_path}")

    if input_path.is_dir():
        if output_dir is None:
            output_dir = default_output_dir
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise Md2PptError(f"Could not create output directory: {output_dir}") from exc

        written: list[Path] = []
        for markdown_path in sorted(input_path.rglob("*.md")):
            relative_output = output_dir / markdown_path.relative_to(input_path).with_suffix(".pptx")
            try:
                relative_output.parent.mkdir(parents=True, exist_ok=True)
                written_paths = convert_single_file(markdown_path, relative_output, template_dir)
                written.extend(written_paths)
                for written_path in written_paths:
                    print(f"Wrote {written_path}")
            except Md2PptError as exc:
                failures.append(f"{markdown_path}: {exc}")
            except Exception as exc:
                failures.append(f"{markdown_path}: unexpected error: {exc}")

        if not written and not failures:
            print(f"No markdown files found in {input_path}")
        elif written:
            print(f"Converted {len(written)} file(s) under {input_path}")
        return failures

    if output_path is None:
        default_output_dir.mkdir(parents=True, exist_ok=True)
        target_output = default_output_dir / input_path.with_suffix(".pptx").name
    else:
        target_output = output_path

    written_paths = convert_single_file(input_path, target_output, template_dir)
    for written_path in written_paths:
        print(f"Wrote {written_path}")
    return failures


def convert_single_file(markdown_path: Path, output_path: Path, template_dir: Path | None) -> list[Path]:
    document = parse_markdown_file(markdown_path)
    slide_specs = build_slide_specs(document)
    template_path = resolve_template_path(markdown_path, template_dir)
    variant_outputs = build_variant_output_paths(output_path)

    render_presentation(slide_specs, variant_outputs["app"], template_path, theme="app")
    render_presentation(slide_specs, variant_outputs["custom"], template_path, theme="custom")

    for variant_name, variant_output in variant_outputs.items():
        validation = validate_presentation_coverage(markdown_path, variant_output)
        print(
            f"[{variant_name}] Validation coverage: {validation.coverage:.0%} ({validation.covered_terms}/{validation.source_terms} source terms)",
            file=sys.stderr,
        )
        if not validation.is_passing:
            print(
                f"[{variant_name}] Warning: coverage below target. Missing sample terms: {', '.join(validation.missing_terms[:8])}",
                file=sys.stderr,
            )

    return list(variant_outputs.values())


def build_variant_output_paths(output_path: Path) -> dict[str, Path]:
    app_output = output_path.with_name(f"{output_path.stem}-our-design.pptx")
    custom_output = output_path.with_name(f"{output_path.stem}-your-design.pptx")
    return {"app": app_output, "custom": custom_output}


def resolve_template_path(markdown_path: Path, template_dir: Path | None) -> Path | None:
    if template_dir:
        candidates = [
            template_dir / f"Template_{markdown_path.stem}.pptx",
            template_dir / f"{markdown_path.stem}.pptx",
        ]
        for candidate in candidates:
            if candidate.exists():
                return candidate
        return None

    for parent in markdown_path.parents:
        sibling = parent / "Slide Master" / f"Template_{markdown_path.stem}.pptx"
        if sibling.exists():
            return sibling
    return None

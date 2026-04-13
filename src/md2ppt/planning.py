from __future__ import annotations

import ast
import json
import hashlib
import os
import sys
import time
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from pydantic import BaseModel, ConfigDict, Field, field_validator

from .errors import Md2PptError
from .models import Block, BulletItem, MarkdownDocument, Section, SlideSpec
from .semantic import compact_blocks


class PlannedSlide(BaseModel):
    model_config = ConfigDict(extra="ignore")

    type: str
    layout: str = ""
    slide_number: int | str = 0
    viz_check: str = ""
    title: str
    subtitle: str = ""
    number: str = ""
    section_number: str = ""
    columns: int | None = None
    chart_type: str = ""
    source: str = ""
    text: str = ""
    render_code: str = ""
    stat_label: str = ""
    stat_value: str = ""
    bullets: list[str] = Field(default_factory=list)
    items: list[Any] = Field(default_factory=list)
    stats: list[Any] = Field(default_factory=list)
    icon_grid_items: list[Any] = Field(default_factory=list)
    numbered_steps: list[Any] = Field(default_factory=list)
    left_column: list[Any] = Field(default_factory=list)
    right_column: list[Any] = Field(default_factory=list)
    chart_data: Any = ""
    left: dict[str, Any] = Field(default_factory=dict)
    right: dict[str, Any] = Field(default_factory=dict)
    steps: list[Any] = Field(default_factory=list)
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    data: list[Any] = Field(default_factory=list)

    @field_validator(
        "bullets",
        "items",
        "stats",
        "icon_grid_items",
        "numbered_steps",
        "left_column",
        "right_column",
        "steps",
        "headers",
        "data",
        mode="before",
    )
    @classmethod
    def _coerce_sequence_fields(cls, value: Any) -> list[Any]:
        if value is None or value == "":
            return []
        if isinstance(value, list):
            return value
        if isinstance(value, tuple):
            return list(value)
        return [value]


class SlidePlan(BaseModel):
    model_config = ConfigDict(extra="ignore")

    slides: list[PlannedSlide] = Field(default_factory=list)

    @classmethod
    def from_payload(cls, payload: Any) -> "SlidePlan":
        if isinstance(payload, list):
            payload = {"slides": payload}
        if isinstance(payload, dict) and "slides" in payload:
            normalized_slides = []
            for slide in payload.get("slides", []):
                normalized_slide = dict(slide)
                if "type" not in normalized_slide:
                    if "layout" in normalized_slide:
                        normalized_slide["type"] = normalized_slide["layout"]
                    elif "kind" in normalized_slide:
                        normalized_slide["type"] = normalized_slide["kind"]
                if "layout" not in normalized_slide and "type" in normalized_slide:
                    normalized_slide["layout"] = normalized_slide["type"]
                normalized_slides.append(normalized_slide)
            payload = {"slides": normalized_slides}
        return cls.model_validate(payload)


LLM_PROVIDER_ENV = "MD2PPT_LLM_PROVIDER"
LLM_MODEL_ENV = "MD2PPT_LLM_MODEL"
LLM_TIMEOUT_ENV = "MD2PPT_LLM_TIMEOUT"
GEMINI_API_KEY_ENV = "GEMINI_API_KEY"
GOOGLE_API_KEY_ENV = "GOOGLE_API_KEY"
GEMINI_MAX_RETRIES = 1
GEMINI_INITIAL_BACKOFF_SECONDS = 2.0
CACHE_VERSION = 5
CACHE_DIR = Path.cwd() / "generated" / "plan-cache"


SYSTEM_PROMPT = """
You are a presentation strategist converting markdown to a JSON slide plan.
STRICT RULES:
1. ONE IDEA PER SLIDE: Split multi-idea content.
2. VISUALIZE FIRST: Always evaluate "Can this be visualized?" before using text.
3. LENGTH LIMITS (Max Words): Title≤7, Bullet≤18, Icon Label≤4, Icon Detail≤12, Stat Label≤5. Use sentence fragments only. 
4. ITEM LIMITS (Max Count): Bullets≤7, Icon Grid Items≤6, Timeline Steps≤5.
5. EXECUTIVE SUMMARY MUST BE VISUAL: use 4-5 concise takeaways, short stat lines, or a compact card-friendly structure. Avoid long paragraphs.
6. FORBIDDEN:
   - Numbers in bullets (use layout `stat_callout` instead)
   - Steps in bullets (use layout `numbered_steps` instead)
   - Mixed layouts (exactly 1 layout per slide)
   - Invalid icons (Permitted: chart, shield, warning, globe, money, gear, people, check, bulb, target, lock, arrow, star, graph, document, clock, building, network)
7. RENDER CODE REQUIRED: every slide must include a `render_code` field containing concise python-pptx style rendering instructions. Keep it short, specific, and JSON string safe. No markdown fences.
8. Use only renderer-supported layout names: title, agenda, executive_summary, stat_callout, icon_grid, numbered_steps, two_column, chart, key_takeaways, divider.
    - Do not invent aliases like two_column_panel.
    - For two_column slides, use left_column/right_column or left/right.
    - For icon grids, use icon_grid_items or items.
    - For step slides, use numbered_steps or steps.
    - For charts, use chart_data as simple label:value pairs or a structured object.
9. RENDER CODE IS THE SOURCE OF TRUTH: the renderer will use render_code first. Make it specific enough to describe the actual layout and content.
"""


USER_PROMPT = """
MARKDOWN:
---
{markdown_text}
---
Create a {slide_count}-slide plan. 
MANDATORY FLOW: 
1:title → 2:agenda → 3:executive_summary → 4 to N-1:content (vary layouts) → N:key_takeaways.
For EVERY content slide, record your decision in "viz_check" before assigning the layout. 
For EVERY slide, include a concise "render_code" field describing how the slide should be drawn.
Prefer layout-specific render code, such as cards, two-column panels, charts, callouts, or timelines.
OUTPUT ONLY JSON.
"""


def plan_document(document: MarkdownDocument) -> SlidePlan | None:
    cached_plan = load_cached_plan(document)
    if cached_plan is not None:
        return cached_plan

    provider = select_provider()

    prompt = build_user_prompt(document)

    if provider == "gemini":
        raw_text = call_gemini(prompt)
    else:
        raise Md2PptError(f"Unsupported LLM provider: {provider}. Only gemini is supported.")

    echo_api_response(provider, raw_text)

    if not raw_text:
        raise Md2PptError(f"[{provider}] API response was empty")

    slide_plan = SlidePlan.from_payload(parse_json_payload(raw_text))
    save_cached_plan(document, slide_plan)
    return slide_plan


def load_cached_plan(document: MarkdownDocument) -> SlidePlan | None:
    cache_path = plan_cache_path(document)
    if cache_path is None or not cache_path.exists():
        return None

    try:
        cached_payload = json.loads(cache_path.read_text(encoding="utf-8"))
    except Exception:
        return None

    if not isinstance(cached_payload, dict):
        return None

    source_path = str(cached_payload.get("source_path", ""))
    if not document.source_path or source_path != document.source_path:
        return None

    if cached_payload.get("cache_version") != CACHE_VERSION:
        return None

    source_mtime = cached_payload.get("source_mtime")
    if source_mtime is None:
        return None

    try:
        current_mtime = Path(document.source_path).stat().st_mtime
    except OSError:
        return None

    if abs(float(source_mtime) - current_mtime) > 0.001:
        return None

    plan_payload = cached_payload.get("plan")
    if plan_payload is None:
        return None

    print(f"[gemini] Using cached slide plan: {cache_path}", file=sys.stderr)
    return SlidePlan.from_payload(plan_payload)


def save_cached_plan(document: MarkdownDocument, slide_plan: SlidePlan) -> None:
    cache_path = plan_cache_path(document)
    if cache_path is None:
        return

    try:
        source_mtime = Path(document.source_path).stat().st_mtime if document.source_path else None
    except OSError:
        source_mtime = None

    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_payload = {
        "cache_version": CACHE_VERSION,
        "source_path": document.source_path,
        "source_mtime": source_mtime,
        "plan": slide_plan.model_dump(mode="json"),
    }
    cache_path.write_text(json.dumps(cache_payload, indent=2, ensure_ascii=False), encoding="utf-8")


def plan_cache_path(document: MarkdownDocument) -> Path | None:
    if not document.source_path:
        return None

    source = Path(document.source_path)
    if not source.name:
        return None

    normalized_name = "".join(char.lower() if char.isalnum() else "-" for char in source.stem).strip("-")
    normalized_name = normalized_name[:40] if normalized_name else "markdown"
    digest = hashlib.sha1(document.source_path.encode("utf-8")).hexdigest()[:10]
    return CACHE_DIR / f"{normalized_name}-{digest}.json"


def select_provider() -> str | None:
    configured = os.getenv(LLM_PROVIDER_ENV, "auto").strip().lower()
    if configured not in {"auto", "gemini"}:
        raise Md2PptError("Only gemini is supported as an LLM provider.")

    if get_api_key([GEMINI_API_KEY_ENV, GOOGLE_API_KEY_ENV]):
        return "gemini"

    raise Md2PptError("No Gemini API key is configured. Set GEMINI_API_KEY or GOOGLE_API_KEY.")


def get_api_key(variable_names: list[str]) -> str | None:
    for variable_name in variable_names:
        value = os.getenv(variable_name)
        if value and not is_placeholder_value(value):
            return value
    return None


def is_placeholder_value(value: str) -> bool:
    normalized = value.strip().lower()
    return normalized.startswith("replace-with-your-") or normalized in {
        "replace-me",
        "changeme",
        "your-api-key-here",
        "your-key-here",
    }


def echo_api_response(provider: str, raw_text: str) -> None:
    print(f"[{provider}] API response:", file=sys.stderr)
    print(raw_text, file=sys.stderr)


def estimate_slide_count(document: MarkdownDocument) -> int:
    estimated = 10 + min(5, max(0, len(document.sections) // 2))
    return max(10, min(15, estimated))


def build_user_prompt(document: MarkdownDocument) -> str:
    markdown_text = (document.prompt_text or document.source_text).strip()
    prompt = USER_PROMPT.replace("{markdown_text}", markdown_text)
    return prompt.replace("{slide_count}", str(estimate_slide_count(document)))


def call_gemini(prompt: str) -> str:
    api_key = get_api_key([GEMINI_API_KEY_ENV, GOOGLE_API_KEY_ENV])
    if not api_key:
        raise ValueError("Gemini API key is missing")

    model = os.getenv(LLM_MODEL_ENV, "gemini-2.5-pro")
    timeout = float(os.getenv(LLM_TIMEOUT_ENV, "60"))

    body = {
        "systemInstruction": {
            "parts": [{"text": SYSTEM_PROMPT}],
        },
        "contents": [
            {
                "role": "user",
                "parts": [{"text": prompt}],
            }
        ],
        "generationConfig": {
            "temperature": 0.3,
            "responseMimeType": "application/json",
        },
    }

    request = Request(
        f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}",
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    backoff = GEMINI_INITIAL_BACKOFF_SECONDS
    last_error: Exception | None = None

    for attempt in range(1, GEMINI_MAX_RETRIES + 1):
        try:
            with urlopen(request, timeout=timeout) as response:
                response_body = json.loads(response.read().decode("utf-8"))
            break
        except HTTPError as exc:
            last_error = exc
            error_body = read_http_error_body(exc)
            error_details = format_http_error(exc, error_body, model, attempt)
            if exc.code != 429 or attempt == GEMINI_MAX_RETRIES:
                raise Md2PptError(error_details) from exc

            retry_after = parse_retry_after_seconds(exc.headers.get("Retry-After"))
            sleep_seconds = retry_after if retry_after is not None else backoff
            print(error_details, file=sys.stderr)
            print(f"[gemini] Retrying in {sleep_seconds:.1f}s (attempt {attempt}/{GEMINI_MAX_RETRIES})", file=sys.stderr)
            time.sleep(sleep_seconds)
            backoff = min(backoff * 2, 30.0)
            continue
        except (URLError, TimeoutError, OSError, ValueError) as exc:
            raise Md2PptError(f"Gemini request failed: {exc}") from exc
    else:
        if last_error is not None:
            raise Md2PptError("Gemini request failed after retries") from last_error
        raise Md2PptError("Gemini request failed after retries")

    candidates = response_body.get("candidates", [])
    if not candidates:
        return ""

    content = candidates[0].get("content", {}) if isinstance(candidates[0], dict) else {}
    parts = content.get("parts", []) if isinstance(content, dict) else []
    if parts and isinstance(parts, list):
        return "".join(part.get("text", "") for part in parts if isinstance(part, dict))
    return ""


def parse_retry_after_seconds(value: str | None) -> float | None:
    if not value:
        return None
    try:
        return max(0.0, float(value))
    except ValueError:
        return None


def read_http_error_body(exc: HTTPError) -> str:
    try:
        raw = exc.read()
    except Exception:
        return ""
    if not raw:
        return ""
    try:
        return raw.decode("utf-8", errors="replace")
    except Exception:
        return repr(raw)


def format_http_error(exc: HTTPError, error_body: str, model: str, attempt: int) -> str:
    header_lines: list[str] = []
    retry_after = exc.headers.get("Retry-After") if exc.headers else None
    if retry_after:
        header_lines.append(f"Retry-After: {retry_after}")

    body_summary = error_body.strip()
    if body_summary:
        try:
            parsed_body = json.loads(body_summary)
            body_summary = json.dumps(parsed_body, indent=2, ensure_ascii=False)
        except Exception:
            pass

    message_lines = [
        f"Gemini request failed for model {model} on attempt {attempt}/{GEMINI_MAX_RETRIES}.",
        f"HTTP {exc.code}: {exc.reason}",
    ]
    if header_lines:
        message_lines.extend(header_lines)
    if body_summary:
        message_lines.append("Response body:")
        message_lines.append(body_summary)
    message_lines.append("This usually means the API rate limit, quota, or access policy was hit.")
    return "\n".join(message_lines)


def parse_json_payload(raw_text: str) -> Any:
    stripped = raw_text.strip()
    if stripped.startswith("```"):
        stripped = stripped.strip("`")

    try:
        return json.loads(stripped)
    except json.JSONDecodeError:
        start = stripped.find("{")
        end = stripped.rfind("}")
        if start >= 0 and end > start:
            return json.loads(stripped[start : end + 1])
        start = stripped.find("[")
        end = stripped.rfind("]")
        if start >= 0 and end > start:
            return json.loads(stripped[start : end + 1])
        raise


def build_prompt_payload(document: MarkdownDocument) -> dict[str, Any]:
    return {
        "document": {
            "title": document.title,
            "subtitle": document.subtitle,
            "sections": [section_to_payload(section) for section in document.sections],
            "preamble_blocks": [block_to_payload(block) for block in document.preamble_blocks[:4]],
        },
        "instructions": {
            "target_slide_count": [10, 15],
            "output": "Return JSON object {\"slides\": [...]}.",
            "focus": [
                "order content into a compelling storyline",
                "collapse repeated or low-value text",
                "turn numeric tables into table_chart slides",
                "turn ordered procedures into timeline slides",
                "use two_column slides for compare/contrast or paired-domain content",
                "use subtitle as a concise insight headline for summary or comparison slides",
                "insert section_divider slides for major sections when useful",
            ],
        },
    }


def section_to_payload(section: Section) -> dict[str, Any]:
    return {
        "heading": section.heading,
        "level": section.level,
        "blocks": [block_to_payload(block) for block in compact_blocks(section.blocks, depth=0)],
        "children": [section_to_payload(child) for child in section.children[:3]],
    }


def block_to_payload(block: Block) -> dict[str, Any]:
    payload: dict[str, Any] = {"kind": block.kind}
    if block.text:
        payload["text"] = block.text
    if block.items:
        payload["items"] = [item.text for item in block.items]
    if block.headers:
        payload["headers"] = block.headers
    if block.rows:
        payload["rows"] = block.rows
    if block.ordered:
        payload["ordered"] = block.ordered
    return payload


def slide_plan_to_specs(plan: SlidePlan, document: MarkdownDocument) -> list[SlideSpec]:
    slides: list[SlideSpec] = []
    for index, slide in enumerate(plan.slides):
        slide_type = (slide.layout or slide.type).lower().strip()
        render_code_spec = slide_code_to_spec(slide, document, index)
        if render_code_spec is not None:
            slides.append(render_code_spec)
            continue
        if index == 0 or slide_type in {"title", "cover"}:
            slides.append(
                SlideSpec(
                    title=slide.title or document.title,
                    kind="cover",
                    subtitle=slide.subtitle or document.subtitle,
                )
            )
            continue

        if slide_type in {"section_divider", "divider"}:
            title = slide.title
            if slide.number:
                title = f"{slide.number}. {title}"
            slides.append(SlideSpec(title=title, kind="divider", subtitle=slide.subtitle))
            continue

        blocks = planned_slide_to_blocks(slide)
        slides.append(SlideSpec(title=slide.title, kind=map_slide_kind(slide_type), subtitle=slide.subtitle, blocks=blocks))

    if not slides:
        slides.append(SlideSpec(title=document.title, kind="cover", subtitle=document.subtitle))
    return slides


def slide_code_to_spec(slide: PlannedSlide, document: MarkdownDocument, index: int) -> SlideSpec | None:
    code = slide.render_code.strip()
    if not code:
        return None

    try:
        expr = ast.parse(code, mode="eval").body
    except SyntaxError:
        return None

    if not isinstance(expr, ast.Call) or not isinstance(expr.func, ast.Name):
        return None

    func_name = expr.func.id.strip().lower()
    kwargs = parse_render_code_kwargs(expr)

    if index == 0 or func_name in {"draw_title_slide", "draw_cover_slide", "title_slide", "cover_slide"}:
        title = as_text(kwargs.get("title")) or slide.title or document.title
        subtitle = as_text(kwargs.get("subtitle")) or slide.subtitle or document.subtitle
        return SlideSpec(title=title, kind="cover", subtitle=subtitle)

    if func_name in {"draw_divider", "draw_section_divider", "divider_slide", "section_divider_slide"}:
        title = as_text(kwargs.get("title")) or slide.title
        subtitle = as_text(kwargs.get("subtitle")) or slide.subtitle
        number = as_text(kwargs.get("number")) or slide.number
        if number:
            title = f"{number}. {title}" if title else number
        return SlideSpec(title=title, kind="divider", subtitle=subtitle)

    if func_name in {"draw_agenda", "agenda_slide"}:
        items = kwargs.get("items") or slide.bullets or []
        blocks = [Block(kind="bullet_list", items=[BulletItem(text=as_text(item), level=0) for item in items if as_text(item)])]
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="content", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    if func_name in {"draw_stat_callout", "stat_callout_slide"}:
        label = as_text(kwargs.get("label")) or as_text(kwargs.get("stat_label")) or slide.stat_label
        value = as_text(kwargs.get("value")) or as_text(kwargs.get("stat_value")) or slide.stat_value
        bullets = kwargs.get("bullets") or kwargs.get("bullet") or kwargs.get("text") or slide.bullets or slide.items or slide.stats or []
        blocks: list[Block] = []
        stat_line = " ".join(part for part in [label, value] if part).strip()
        if stat_line:
            blocks.append(Block(kind="paragraph", text=stat_line))
        bullet_items = [BulletItem(text=as_text(item), level=0) for item in bullets if as_text(item)]
        if bullet_items:
            blocks.append(Block(kind="bullet_list", items=bullet_items))
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="stat_callout", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    if func_name in {"draw_two_column", "draw_two_column_panel", "two_column_slide", "two_column_panel_slide"}:
        left_title = as_text(kwargs.get("left_title"))
        right_title = as_text(kwargs.get("right_title"))
        left_items = kwargs.get("left_items") or kwargs.get("left_column") or kwargs.get("left") or slide.left_column or slide.left.get("bullets", []) or slide.left.get("items", []) or []
        right_items = kwargs.get("right_items") or kwargs.get("right_column") or kwargs.get("right") or slide.right_column or slide.right.get("bullets", []) or slide.right.get("items", []) or []
        blocks: list[Block] = []
        if left_title:
            blocks.append(Block(kind="subheading", text=left_title))
        if left_items:
            blocks.append(Block(kind="bullet_list", items=[BulletItem(text=as_text(item), level=0) for item in left_items if as_text(item)]))
        if right_title:
            blocks.append(Block(kind="subheading", text=right_title))
        if right_items:
            blocks.append(Block(kind="bullet_list", items=[BulletItem(text=as_text(item), level=0) for item in right_items if as_text(item)]))
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="two_column", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    if func_name in {"draw_icon_grid", "icon_grid_slide"}:
        items = kwargs.get("items") or slide.icon_grid_items or slide.items or slide.bullets or []
        bullets = [BulletItem(text=icon_grid_item_text(item), level=0) for item in items if icon_grid_item_text(item)]
        blocks = [Block(kind="bullet_list", items=bullets)] if bullets else []
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="icon_grid", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    if func_name in {"draw_numbered_steps", "draw_timeline", "draw_process", "numbered_steps_slide", "timeline_slide", "process_slide"}:
        steps = kwargs.get("steps") or slide.numbered_steps or slide.steps or slide.items or slide.bullets or []
        ordered_items = [BulletItem(text=as_text(item), level=0) for item in steps if as_text(item)]
        blocks = [Block(kind="ordered_list", items=ordered_items, ordered=True)] if ordered_items else []
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="numbered_steps", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    if func_name in {"draw_bar_chart", "draw_chart", "chart_slide"}:
        chart_data = kwargs.get("data") or kwargs.get("chart_data") or slide.chart_data
        headers, rows = chart_data_to_table(chart_data)
        blocks = [Block(kind="table", headers=headers, rows=rows)] if headers or rows else []
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="chart", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    if func_name in {"draw_key_takeaways", "key_takeaways_slide"}:
        items = kwargs.get("items") or slide.bullets or slide.items or []
        bullets = [BulletItem(text=as_text(item), level=0) for item in items if as_text(item)]
        blocks = [Block(kind="bullet_list", items=bullets)] if bullets else []
        return SlideSpec(title=as_text(kwargs.get("title")) or slide.title, kind="summary", subtitle=as_text(kwargs.get("subtitle")) or slide.subtitle, blocks=blocks)

    return None


def parse_render_code_kwargs(expr: ast.Call) -> dict[str, Any]:
    kwargs: dict[str, Any] = {}
    for keyword in expr.keywords:
        if not keyword.arg:
            continue
        try:
            kwargs[keyword.arg] = ast.literal_eval(keyword.value)
        except Exception:
            kwargs[keyword.arg] = None
    return kwargs


def as_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def icon_grid_item_text(item: Any) -> str:
    if isinstance(item, dict):
        label = as_text(item.get("label") or item.get("title") or item.get("heading"))
        detail = as_text(item.get("detail") or item.get("description") or item.get("value"))
        if label and detail:
            return f"{label}: {detail}"
        return label or detail
    return as_text(item)


def chart_data_to_table(chart_data: Any) -> tuple[list[str], list[list[str]]]:
    if isinstance(chart_data, dict):
        labels = chart_data.get("labels") or []
        values = chart_data.get("values") or []
        if labels and values:
            return ["Category", "Value"], [[as_text(label), as_text(value)] for label, value in zip(labels, values)]
        if len(chart_data) == 1:
            key = next(iter(chart_data))
            value = chart_data[key]
            if isinstance(value, dict):
                return ["Category", "Value"], [[as_text(k), as_text(v)] for k, v in value.items()]

    if isinstance(chart_data, str):
        return parse_chart_data_text(chart_data)

    if isinstance(chart_data, list) and chart_data:
        first_item = chart_data[0]
        if isinstance(first_item, dict):
            headers = list(first_item.keys())
            rows = [[as_text(row.get(header, "")) for header in headers] for row in chart_data if isinstance(row, dict)]
            return headers, rows

    return [], []


def map_slide_kind(slide_type: str) -> str:
    if slide_type in {"executive_summary", "exec_summary", "summary", "key_takeaways"}:
        return "summary"
    if slide_type in {"icon_grid", "icon_grid_items"}:
        return "icon_grid"
    if slide_type in {"numbered_steps", "timeline", "process"}:
        return "numbered_steps"
    if slide_type in {"two_column", "two_column_panel", "comparison", "compare"}:
        return "two_column"
    if slide_type in {"stat_callout", "chart", "data_table", "table_chart", "bullet_list"}:
        return slide_type
    return "content"


def planned_slide_to_blocks(slide: PlannedSlide) -> list[Block]:
    slide_type = (slide.layout or slide.type).lower().strip()

    if slide_type in {"agenda", "bullet_list", "exec_summary", "summary", "icon_grid", "icon_grid_items", "stat_callout", "key_takeaways"}:
        items = slide.icon_grid_items or slide.bullets or slide.items or slide.stats
        bullets = [BulletItem(text=normalize_item_text(item), level=0) for item in items if normalize_item_text(item)]
        return [Block(kind="bullet_list", items=bullets)]

    if slide_type in {"executive_summary", "exec_summary", "summary"} and slide.text.strip():
        return [Block(kind="paragraph", text=slide.text.strip())]

    if slide_type == "stat_callout":
        blocks: list[Block] = []
        stat_line = " ".join(part for part in [slide.stat_label.strip(), slide.stat_value.strip()] if part).strip()
        if stat_line:
            blocks.append(Block(kind="paragraph", text=stat_line))
        items = slide.bullets or slide.items or slide.stats
        bullets = [BulletItem(text=normalize_item_text(item), level=0) for item in items if normalize_item_text(item)]
        if bullets:
            blocks.append(Block(kind="bullet_list", items=bullets))
        return blocks

    if slide_type in {"timeline", "process", "numbered_steps"}:
        items = slide.numbered_steps or slide.steps or slide.items or slide.bullets
        ordered_items = [BulletItem(text=normalize_item_text(item), level=0) for item in items if normalize_item_text(item)]
        return [Block(kind="ordered_list", items=ordered_items, ordered=True)]

    if slide_type in {"numbered_points", "content", "agenda"}:
        items = slide.items or slide.bullets
        if items:
            return [Block(kind="bullet_list", items=[BulletItem(text=normalize_item_text(item), level=0) for item in items if normalize_item_text(item)])]

    if slide_type in {"two_column", "two_column_panel", "comparison", "compare"}:
        blocks: list[Block] = []
        left_source = slide.left_column or slide.left.get("bullets", []) or slide.left.get("items", []) or slide.left.get("text", [])
        right_source = slide.right_column or slide.right.get("bullets", []) or slide.right.get("items", []) or slide.right.get("text", [])
        left_heading = str(slide.left.get("heading", "") or slide.left.get("title", "")).strip()
        right_heading = str(slide.right.get("heading", "") or slide.right.get("title", "")).strip()
        left_bullets = [BulletItem(text=normalize_item_text(item), level=0) for item in left_source if normalize_item_text(item)]
        right_bullets = [BulletItem(text=normalize_item_text(item), level=0) for item in right_source if normalize_item_text(item)]
        if left_heading:
            blocks.append(Block(kind="subheading", text=left_heading))
        if left_bullets:
            blocks.append(Block(kind="bullet_list", items=left_bullets))
        if right_heading:
            blocks.append(Block(kind="subheading", text=right_heading))
        if right_bullets:
            blocks.append(Block(kind="bullet_list", items=right_bullets))
        return blocks

    if slide_type == "chart":
        if isinstance(slide.chart_data, str) and slide.chart_data.strip():
            headers, rows = parse_chart_data_text(slide.chart_data)
            if headers or rows:
                return [Block(kind="table", headers=headers, rows=rows)]
        headers, rows = normalize_chart_data(slide)
        return [Block(kind="table", headers=headers, rows=rows)] if headers or rows else []

    if slide_type in {"table_chart", "table"}:
        headers, rows = normalize_table_data(slide)
        blocks: list[Block] = []
        if headers or rows:
            blocks.append(Block(kind="table", headers=headers, rows=rows))
        if slide.bullets:
            blocks.append(Block(kind="bullet_list", items=[BulletItem(text=normalize_item_text(item), level=0) for item in slide.bullets if normalize_item_text(item)]))
        return blocks

    items = slide.items or slide.bullets
    blocks = [Block(kind="paragraph", text=slide.subtitle)] if slide.subtitle else []
    if items:
        blocks.append(Block(kind="bullet_list", items=[BulletItem(text=normalize_item_text(item), level=0) for item in items if normalize_item_text(item)]))
    return blocks


def normalize_item_text(item: Any) -> str:
    if isinstance(item, str):
        return item.strip()
    if isinstance(item, dict):
        heading = item.get("heading") or item.get("label") or item.get("takeaway") or item.get("title") or item.get("step")
        detail = item.get("detail") or item.get("description") or item.get("value")
        if heading and detail:
            return f"{heading}: {detail}".strip()
        if heading:
            return str(heading).strip()
        if detail:
            return str(detail).strip()
        return ""
    return str(item).strip()


def normalize_chart_data(slide: PlannedSlide) -> tuple[list[str], list[list[str]]]:
    data = slide.data
    if isinstance(data, dict):
        labels = data.get("labels", [])
        values = data.get("values", [])
        unit = str(data.get("unit", "")).strip()
        series_name = str(data.get("series_name", "Value")).strip()
        headers = [slide.source or slide.title or "Category", f"{series_name} {unit}".strip()]
        rows = [[str(label), str(value)] for label, value in zip(labels, values)]
        return headers, rows

    if isinstance(data, list) and data:
        first_item = data[0]
        if isinstance(first_item, dict):
            headers = list(first_item.keys())
            rows = [[str(row.get(header, "")) for header in headers] for row in data if isinstance(row, dict)]
            return headers, rows

    return normalize_table_data(slide)


def parse_chart_data_text(chart_data: str) -> tuple[list[str], list[list[str]]]:
    pairs: list[tuple[str, str]] = []
    normalized = chart_data.replace("\n", ",")
    for chunk in normalized.split(","):
        if ":" not in chunk:
            continue
        label, value = chunk.split(":", 1)
        label = label.strip()
        value = value.strip()
        if label and value:
            pairs.append((label, value))

    if not pairs:
        return [], []

    return ["Category", "Value"], [[label, value] for label, value in pairs]


def normalize_table_data(slide: PlannedSlide) -> tuple[list[str], list[list[str]]]:
    headers = list(slide.headers)
    rows = [list(row) for row in slide.rows]

    if not headers and slide.data:
        first_item = slide.data[0]
        if isinstance(first_item, dict):
            headers = list(first_item.keys())
            for row in slide.data:
                if isinstance(row, dict):
                    rows.append([str(row.get(header, "")) for header in headers])
        elif isinstance(first_item, list):
            if all(isinstance(cell, str) for cell in first_item) and len(slide.data) > 1:
                headers = [str(cell) for cell in first_item]
                for row in slide.data[1:]:
                    if isinstance(row, list):
                        rows.append([str(cell) for cell in row])
            else:
                for row in slide.data:
                    if isinstance(row, list):
                        rows.append([str(cell) for cell in row])

    return headers, rows

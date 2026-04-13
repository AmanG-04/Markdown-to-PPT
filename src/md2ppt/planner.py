from __future__ import annotations

from .planning import plan_document, slide_plan_to_specs


def build_slide_specs(document: MarkdownDocument) -> list[SlideSpec]:
    planned_slide_plan = plan_document(document)
    return slide_plan_to_specs(planned_slide_plan, document)

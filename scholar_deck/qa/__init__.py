"""Deterministic OOXML validation, ISO XSD bridge, academic Design Linter, and visual snapshot renderer."""
from .design_linter import AcademicDesignCritic
from .ooxml_validator import inspect_pptx_layout_metrics, validate_pptx_file
from .pptx_surgery import (
    clean_unpacked_pptx,
    duplicate_template_slide,
    extract_pptx_markdown,
    locate_pptx_skill_dir,
    run_iso_xsd_validation,
)
from .visual_renderer import render_deck_snapshots

__all__ = [
    "AcademicDesignCritic",
    "clean_unpacked_pptx",
    "duplicate_template_slide",
    "extract_pptx_markdown",
    "inspect_pptx_layout_metrics",
    "locate_pptx_skill_dir",
    "render_deck_snapshots",
    "run_iso_xsd_validation",
    "validate_pptx_file",
]

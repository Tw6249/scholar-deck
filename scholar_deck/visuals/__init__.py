"""Multi-engine scientific visualization pipeline."""
from .chart_engine import MatplotlibChartGenerator
from .diagram_engine import VectorDiagramGenerator
from .figure_annotator import FigureAnnotator
from .figure_prep import (
    analyze_figure_slide_readiness,
    autocrop_whitespace,
    compose_horizontal_subpanels,
    render_pdf_vector_trimmed,
)
from .math_engine import MathFormulaGenerator

__all__ = [
    "FigureAnnotator",
    "MathFormulaGenerator",
    "MatplotlibChartGenerator",
    "VectorDiagramGenerator",
    "analyze_figure_slide_readiness",
    "autocrop_whitespace",
    "compose_horizontal_subpanels",
    "render_pdf_vector_trimmed",
]

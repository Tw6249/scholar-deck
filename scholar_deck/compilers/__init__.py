"""Dual-Engine & multi-format target compilers consuming medium-agnostic PresentationIR."""
from .extra_targets import AcademicPosterCompiler, BriefHandoutCompiler, SlidevCompiler
from .pptx_native import PptxNativeCompiler
from .presenter_guide import PresenterGuideCompiler
from .typst_touying import TypstTouyingCompiler

__all__ = [
    "AcademicPosterCompiler",
    "BriefHandoutCompiler",
    "PptxNativeCompiler",
    "PresenterGuideCompiler",
    "SlidevCompiler",
    "TypstTouyingCompiler",
]

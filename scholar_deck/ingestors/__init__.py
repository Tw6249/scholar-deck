"""Source ingestors converting papers (LaTeX/PDF/MD) and codebases into EvidenceGraph."""
from .code_ingestor import CodeRepoIngestor
from .latex_ingestor import LatexIngestor
from .pdf_ingestor import PdfIngestor
from .pipeline import MarkdownIngestor, ingest_sources

__all__ = [
    "CodeRepoIngestor",
    "LatexIngestor",
    "MarkdownIngestor",
    "PdfIngestor",
    "ingest_sources",
]

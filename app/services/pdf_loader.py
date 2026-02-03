from pathlib import Path
from typing import List

from langchain_community.document_loaders import PyPDFLoader


def load_pdf_text(path: Path) -> List[str]:
    """Load a PDF and return a list of page texts."""
    loader = PyPDFLoader(str(path))
    docs = loader.load()
    return [d.page_content for d in docs]

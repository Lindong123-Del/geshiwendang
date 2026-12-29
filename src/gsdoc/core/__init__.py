"""gsdoc 核心文档处理引擎统一导出。"""

from __future__ import annotations

from gsdoc.core.docx_ops import (
    DOCX_STYLE_PRESETS,
    docx_fill_template,
    docx_inspect,
    docx_normalize_style,
    docx_to_markdown,
    markdown_to_docx,
)
from gsdoc.core.office_convert import (
    OFFICE_TO_PDF_EXTENSIONS,
    office_convert,
    office_to_pdf,
)
from gsdoc.core.pdf_convert import pdf_convert
from gsdoc.core.pdf_ops import (
    parse_page_spec,
    pdf_compress,
    pdf_extract_pages,
    pdf_inspect,
    pdf_merge,
    pdf_protect,
    pdf_rotate,
    pdf_split,
    pdf_to_images,
)
from gsdoc.core.pptx_ops import (
    pptx_fill_template,
    pptx_from_outline,
    pptx_inspect,
)
from gsdoc.core.watermark import (
    remove_docx_watermark,
    remove_pdf_watermark,
    remove_watermark,
)
from gsdoc.core.xlsx_ops import (
    csv_to_xlsx,
    xlsx_append_rows,
    xlsx_inspect,
    xlsx_merge,
    xlsx_to_csv,
    xlsx_update_cells,
)

__all__ = [
    # PDF 基础与页面操作
    "parse_page_spec",
    "pdf_inspect",
    "pdf_compress",
    "pdf_merge",
    "pdf_split",
    "pdf_extract_pages",
    "pdf_rotate",
    "pdf_protect",
    "pdf_to_images",
    # PDF 转换与水印清理
    "pdf_convert",
    "remove_pdf_watermark",
    "remove_docx_watermark",
    "remove_watermark",
    # Word (DOCX)
    "DOCX_STYLE_PRESETS",
    "docx_inspect",
    "docx_fill_template",
    "docx_normalize_style",
    "docx_to_markdown",
    "markdown_to_docx",
    # Excel (XLSX / CSV)
    "xlsx_inspect",
    "xlsx_update_cells",
    "xlsx_append_rows",
    "xlsx_merge",
    "xlsx_to_csv",
    "csv_to_xlsx",
    # PowerPoint (PPTX)
    "pptx_inspect",
    "pptx_fill_template",
    "pptx_from_outline",
    # 统一 Office / 跨格式转换
    "OFFICE_TO_PDF_EXTENSIONS",
    "office_to_pdf",
    "office_convert",
]

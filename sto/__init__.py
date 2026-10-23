"""
Автоматический нормоконтроль и форматирование DOCX документов по стандарту СТО 7.5.04–2019
(Сибирский государственный университет науки и технологий имени академика М.Ф. Решетнева)
"""

from .config import (
    VERSION,
    PRIMARY_FONT,
    FALLBACK_FONT,
    PAGE_WIDTH_MM,
    PAGE_HEIGHT_MM,
    A4_WIDTH_MM,
    A4_HEIGHT_MM,
    MARGIN_LEFT_MM,
    MARGIN_RIGHT_MM,
    MARGIN_TOP_MM,
    MARGIN_BOTTOM_MM,
    CONTENT_WIDTH_MM,
    FIRST_LINE_INDENT_MM,
    FONT_SIZE_MAIN,
    FONT_SIZE_TABLE_TITLE,
    FONT_SIZE_TABLE_CONTENT,
    FONT_SIZE_FIGURE_TITLE,
    FONT_SIZE_FOOTER,
    REQUIRED_STRUCTURE_BY_WORK_TYPE,
    WORK_TYPES,
)

__version__ = VERSION

from .classifier import (
    analyze_document_zones,
    classify_document,
    classify_paragraph,
    DocumentZone,
    ParagraphType,
)

from .validator import (
    validate_document,
    NormocontrolReport,
)

from .formatter import (
    process_docx_document,
    configure_document_styles,
    setup_page_geometry_and_footers,
    format_tables,
    format_paragraphs,
    update_document_via_word_com,
)

from .typography import (
    clean_run_text,
    process_paragraph_typography,
    apply_latin_italics,
)

from .xml_helpers import (
    set_run_fonts,
    add_page_number_to_footer,
    suppress_hyphens,
    add_right_tab_stop,
    set_table_borders_and_styling,
    set_table_width,
    remove_paragraph,
    has_drawing,
    has_omath,
    normalize_numbering_bullet_markers,
    expand_word_auto_numbered_headings,
)

from .bibliography import (
    SourceCategory,
    format_book,
    format_journal_article,
    format_collection_article,
    format_law,
    format_standard,
    format_web_resource,
    format_dissertation,
    format_patent,
    format_foreign,
    sort_bibliography,
    create_bibliography_docx,
    export_bibliography_txt,
    interactive_bibliography_cli,
)

from .colors import (
    enable_ansi_support,
    strip_ansi,
    colorize,
    red,
    green,
    yellow,
    cyan,
    bold,
    colorize_report_text,
)


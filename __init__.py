"""
Power Query Clipboard Manager Package
"""

from .core import (
    MashupPackage,
    MashupMetadata,
    QueryItem,
    QueryGroup,
    parse_mashup_xml,
    build_mashup_xml,
    scaffold_from_m,
    to_yaml_str,
    from_yaml_or_json,
    export_to_folder,
    import_from_folder,
)
from .clipboard import get_clipboard, ClipboardProvider

__version__ = "1.0.0"

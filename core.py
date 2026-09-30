"""
Core engine for Power Query Mashup serialization, deserialization, and M-code scaffolding.
Handles the conversion between Power Query's internal XML format, human-readable
representations (JSON, YAML, folder structure), and pure M code.
"""

from __future__ import annotations

import json
import os
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union
from xml.dom import minidom

MASHUP_NAMESPACE = "http://schemas.microsoft.com/DataMashup"


@dataclass
class MashupMetadata:
    """Represents application and environment metadata for Power Query."""
    client: str = "PBIDesktop"
    version: str = "2.128.0.0"
    min_version: str = "2.25.0.0"
    culture: str = "en-US"
    safe_combine: bool = True

    def to_dict(self) -> Dict[str, Any]:
        """Convert metadata to dictionary for serialization."""
        return {
            "client": self.client,
            "version": self.version,
            "min_version": self.min_version,
            "culture": self.culture,
            "safe_combine": self.safe_combine,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> MashupMetadata:
        """Instantiate metadata from dictionary with default fallbacks."""
        return cls(
            client=data.get("client", "PBIDesktop"),
            version=data.get("version", "2.128.0.0"),
            min_version=data.get("min_version", "2.25.0.0"),
            culture=data.get("culture", "en-US"),
            safe_combine=data.get("safe_combine", True),
        )


@dataclass
class QueryItem:
    """Represents an individual Power Query definition with formula and properties."""
    name: str
    formula: str
    description: str = ""
    load_to_report: bool = True
    is_parameter_query: bool = False
    is_direct_query: bool = False
    group: str = ""  # Hierarchy path e.g. "Staging/Source Data" or empty for root

    def to_dict(self) -> Dict[str, Any]:
        """Serialize query item to human-friendly dictionary."""
        res: Dict[str, Any] = {
            "name": self.name,
            "load_to_report": self.load_to_report,
            "is_parameter_query": self.is_parameter_query,
            "is_direct_query": self.is_direct_query,
        }
        if self.description:
            res["description"] = self.description
        if self.group:
            res["group"] = self.group
        res["formula"] = self.formula
        return res

    @classmethod
    def from_dict(cls, data: Dict[str, Any], default_group: str = "") -> QueryItem:
        """Create query item from dictionary, handling parameter heuristics."""
        formula = data.get("formula", "").strip()
        is_param = data.get("is_parameter_query", False)
        # Auto-detect parameter metadata inside M code if not explicitly set
        if not is_param and "IsParameterQuery=true" in formula.replace(" ", ""):
            is_param = True

        load_to_rep = data.get("load_to_report", not is_param)

        return cls(
            name=data.get("name", "Query1"),
            formula=formula,
            description=data.get("description", ""),
            load_to_report=load_to_rep,
            is_parameter_query=is_param,
            is_direct_query=data.get("is_direct_query", False),
            group=data.get("group", default_group),
        )


@dataclass
class QueryGroup:
    """Represents a folder/group containing queries and nested groups."""
    name: str
    description: str = ""
    items: List[Union[QueryItem, QueryGroup]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        """Serialize group and its nested items to dictionary."""
        res: Dict[str, Any] = {
            "group": self.name,
        }
        if self.description:
            res["description"] = self.description
        res["items"] = [item.to_dict() for item in self.items]
        return res


@dataclass
class MashupPackage:
    """Complete Power Query package containing metadata and query/group items."""
    metadata: MashupMetadata = field(default_factory=MashupMetadata)
    items: List[Union[QueryItem, QueryGroup]] = field(default_factory=list)

    def all_queries(self) -> List[QueryItem]:
        """Flatten and return all queries in package regardless of folder nesting."""
        queries: List[QueryItem] = []

        def _traverse(it: Union[QueryItem, QueryGroup], current_path: str):
            if isinstance(it, QueryItem):
                q = QueryItem(
                    name=it.name,
                    formula=it.formula,
                    description=it.description,
                    load_to_report=it.load_to_report,
                    is_parameter_query=it.is_parameter_query,
                    is_direct_query=it.is_direct_query,
                    group=current_path or it.group,
                )
                queries.append(q)
            elif isinstance(it, QueryGroup):
                sub_path = f"{current_path}/{it.name}" if current_path else it.name
                for sub in it.items:
                    _traverse(sub, sub_path)

        for item in self.items:
            _traverse(item, "")
        return queries

    def to_dict(self) -> Dict[str, Any]:
        """Convert entire package to a clean, user-readable nested dictionary."""
        return {
            "metadata": self.metadata.to_dict(),
            "items": [item.to_dict() for item in self.items],
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> MashupPackage:
        """Parse structured dictionary into a MashupPackage."""
        meta = MashupMetadata.from_dict(data.get("metadata", {}))
        raw_items = data.get("items", [])
        parsed_items: List[Union[QueryItem, QueryGroup]] = []

        def _parse_item(item_data: Dict[str, Any], current_group: str = "") -> Union[QueryItem, QueryGroup]:
            if "group" in item_data and "items" in item_data:
                # It's an explicit group node
                grp_name = item_data["group"]
                grp = QueryGroup(name=grp_name, description=item_data.get("description", ""))
                grp.items = [_parse_item(sub, f"{current_group}/{grp_name}" if current_group else grp_name)
                             for sub in item_data.get("items", [])]
                return grp
            else:
                return QueryItem.from_dict(item_data, default_group=current_group)

        for it in raw_items:
            parsed_items.append(_parse_item(it))

        return cls(metadata=meta, items=parsed_items)

    @classmethod
    def from_flat_queries(cls, queries: List[QueryItem], metadata: Optional[MashupMetadata] = None) -> MashupPackage:
        """Reconstruct hierarchical group structure from flat queries with group paths."""
        meta = metadata or MashupMetadata()
        root_items: List[Union[QueryItem, QueryGroup]] = []
        group_registry: Dict[str, QueryGroup] = {}

        def _get_or_create_group(path: str) -> QueryGroup:
            if path in group_registry:
                return group_registry[path]
            parts = [p.strip() for p in path.split("/") if p.strip()]
            parent_group: Optional[QueryGroup] = None
            accumulated_path = ""
            for part in parts:
                accumulated_path = f"{accumulated_path}/{part}" if accumulated_path else part
                if accumulated_path not in group_registry:
                    grp = QueryGroup(name=part)
                    group_registry[accumulated_path] = grp
                    if parent_group is None:
                        root_items.append(grp)
                    else:
                        parent_group.items.append(grp)
                parent_group = group_registry[accumulated_path]
            return parent_group

        for q in queries:
            if q.group:
                grp = _get_or_create_group(q.group)
                grp.items.append(q)
            else:
                root_items.append(q)

        return cls(metadata=meta, items=root_items)


# ==============================================================================
# XML Parsing & Generation
# ==============================================================================

def parse_mashup_xml(xml_content: str) -> MashupPackage:
    """
    Parses Power Query 'Microsoft Mashup Format' XML string into a MashupPackage.
    Handles namespace prefixes and CDATA formula extraction.
    """
    # Clean possible byte order marks or invalid preamble
    clean_xml = xml_content.strip()
    if clean_xml.startswith("\ufeff"):
        clean_xml = clean_xml[1:]

    # Remove namespace declaration prefixes if any for easier parsing
    root = ET.fromstring(clean_xml)

    # Local name helper
    def local_name(tag: str) -> str:
        return tag.split("}")[-1] if "}" in tag else tag

    meta = MashupMetadata()
    for child in root:
        t = local_name(child.tag)
        text = child.text.strip() if child.text else ""
        if t == "Client":
            meta.client = text
        elif t == "Version":
            meta.version = text
        elif t == "MinVersion":
            meta.min_version = text
        elif t == "Culture":
            meta.culture = text
        elif t == "SafeCombine":
            meta.safe_combine = text.lower() == "true"

    def _parse_items(items_el: ET.Element, current_group_path: str = "") -> List[Union[QueryItem, QueryGroup]]:
        results: List[Union[QueryItem, QueryGroup]] = []
        for el in items_el:
            t = local_name(el.tag)
            if t == "Query":
                q_name = el.attrib.get("Name", "Query")
                formula = ""
                description = ""
                load_to_rep = True
                is_param = False
                is_direct = False

                for q_child in el:
                    ct = local_name(q_child.tag)
                    val = q_child.text or ""
                    if ct == "Formula":
                        formula = val
                    elif ct == "Description":
                        description = val
                    elif ct == "LoadToReport":
                        load_to_rep = val.strip().lower() == "true"
                    elif ct == "IsParameterQuery":
                        is_param = val.strip().lower() == "true"
                    elif ct == "IsDirectQuery":
                        is_direct = val.strip().lower() == "true"

                results.append(QueryItem(
                    name=q_name,
                    formula=formula,
                    description=description,
                    load_to_report=load_to_rep,
                    is_parameter_query=is_param,
                    is_direct_query=is_direct,
                    group=current_group_path,
                ))
            elif t == "QueryGroup":
                grp_name = el.attrib.get("Name", "Folder")
                grp_desc = ""
                sub_items_el = None
                for g_child in el:
                    gt = local_name(g_child.tag)
                    if gt == "Description":
                        grp_desc = g_child.text or ""
                    elif gt == "Items":
                        sub_items_el = g_child

                next_path = f"{current_group_path}/{grp_name}" if current_group_path else grp_name
                sub_items = _parse_items(sub_items_el, next_path) if sub_items_el is not None else []
                results.append(QueryGroup(name=grp_name, description=grp_desc, items=sub_items))
        return results

    items_container = None
    for child in root:
        if local_name(child.tag) == "Items":
            items_container = child
            break

    items = _parse_items(items_container) if items_container is not None else []
    return MashupPackage(metadata=meta, items=items)


def build_mashup_xml(package: MashupPackage) -> str:
    """
    Constructs compliant 'Microsoft Mashup Format' XML string from a MashupPackage.
    Wraps formulas inside <![CDATA[ ... ]]> and enforces correct schema hierarchy.
    """
    lines: List[str] = [
        f'<Mashup xmlns="{MASHUP_NAMESPACE}">',
        f'  <Client>{package.metadata.client}</Client>',
        f'  <Version>{package.metadata.version}</Version>',
        f'  <MinVersion>{package.metadata.min_version}</MinVersion>',
        f'  <Culture>{package.metadata.culture}</Culture>',
        f'  <SafeCombine>{"true" if package.metadata.safe_combine else "false"}</SafeCombine>',
        '  <Items>',
    ]

    def _render_query(q: QueryItem, indent: str):
        lines.append(f'{indent}<Query Name="{escape_xml_attr(q.name)}">')
        lines.append(f'{indent}  <Formula><![CDATA[{q.formula}]]></Formula>')
        if q.description:
            lines.append(f'{indent}  <Description>{escape_xml_text(q.description)}</Description>')
        lines.append(f'{indent}  <LoadToReport>{"true" if q.load_to_report else "false"}</LoadToReport>')
        lines.append(f'{indent}  <IsParameterQuery>{"true" if q.is_parameter_query else "false"}</IsParameterQuery>')
        lines.append(f'{indent}  <IsDirectQuery>{"true" if q.is_direct_query else "false"}</IsDirectQuery>')
        lines.append(f'{indent}</Query>')

    def _render_items(item_list: List[Union[QueryItem, QueryGroup]], indent: str):
        for it in item_list:
            if isinstance(it, QueryItem):
                _render_query(it, indent)
            elif isinstance(it, QueryGroup):
                lines.append(f'{indent}<QueryGroup Name="{escape_xml_attr(it.name)}">')
                if it.description:
                    lines.append(f'{indent}  <Description>{escape_xml_text(it.description)}</Description>')
                lines.append(f'{indent}  <Items>')
                _render_items(it.items, indent + "    ")
                lines.append(f'{indent}  </Items>')
                lines.append(f'{indent}</QueryGroup>')

    _render_items(package.items, "    ")
    lines.append('  </Items>')
    lines.append('</Mashup>')

    return "\r\n".join(lines)


def build_plain_text_m(package: MashupPackage) -> str:
    """
    Generates standard text representation of M code suitable for CF_UNICODETEXT clipboard.
    If multiple queries exist, formats them as shared queries or commented blocks.
    """
    queries = package.all_queries()
    if not queries:
        return ""
    if len(queries) == 1:
        return queries[0].formula

    # Multi-query representation
    blocks: List[str] = [
        f"// Power Query M Export - {len(queries)} Queries",
        f"// Client: {package.metadata.client} | Culture: {package.metadata.culture}\n"
    ]
    for q in queries:
        header = f"// ------------------------------------------------------------\n" \
                 f"// Query: {q.name}"
        if q.group:
            header += f" [Group: {q.group}]"
        if q.is_parameter_query:
            header += " [Parameter]"
        if not q.load_to_report:
            header += " [LoadDisabled]"
        blocks.append(header)
        blocks.append(q.formula)
        blocks.append("\n")

    return "\n".join(blocks).strip()


def escape_xml_attr(val: str) -> str:
    """Escape characters for XML attribute values."""
    return val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def escape_xml_text(val: str) -> str:
    """Escape characters for XML node text."""
    return val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


# ==============================================================================
# M-Code Parsing & Scaffolding
# ==============================================================================

def scaffold_from_m(
    m_code: str,
    default_name: str = "ImportedQuery",
    default_group: str = "",
    load_to_report: Optional[bool] = None,
) -> MashupPackage:
    """
    Parses arbitrary M code and generates a complete MashupPackage with metadata skeleton.
    Supports:
    1. Multi-query section syntax (`section Section1; shared Q1 = ...; shared Q2 = ...;`)
    2. Commented queries (`// @Query: Name [group=Folder] [load=false]`)
    3. Single `let ... in ...` expression
    4. Parameter queries (`meta [IsParameterQuery=true]`)
    """
    queries: List[QueryItem] = []

    # Check for Section syntax
    section_pattern = re.compile(
        r'shared\s+([A-Za-z0-9_#"\s]+?)\s*=\s*(.*?)(?=;\s*shared|\s*;\s*\Z)',
        re.DOTALL | re.MULTILINE
    )
    section_matches = list(section_pattern.finditer(m_code))

    if section_matches:
        for match in section_matches:
            raw_name = match.group(1).strip()
            # Clean #"Escaped Name" syntax
            if raw_name.startswith('#"') and raw_name.endswith('"'):
                q_name = raw_name[2:-1]
            else:
                q_name = raw_name

            formula = match.group(2).strip()
            is_param = "IsParameterQuery=true" in formula.replace(" ", "")
            load_rep = load_to_report if load_to_report is not None else not is_param
            queries.append(QueryItem(
                name=q_name,
                formula=formula,
                load_to_report=load_rep,
                is_parameter_query=is_param,
                group=default_group,
            ))
        return MashupPackage.from_flat_queries(queries)

    # Check for comment-based query annotations: // @Query: Name [group=Folder] [load=true/false]
    comment_split = re.split(r'(?m)^//\s*@Query:\s*', m_code)
    if len(comment_split) > 1:
        for chunk in comment_split:
            chunk = chunk.strip()
            if not chunk:
                continue
            lines = chunk.splitlines()
            header_line = lines[0].strip()
            body = "\n".join(lines[1:]).strip()

            # Parse header: QueryName [group=Folder] [load=false] [param=true]
            # Name is everything before first bracket
            match_name = re.match(r'^([^\[]+)(.*)$', header_line)
            q_name = match_name.group(1).strip() if match_name else default_name
            params_str = match_name.group(2) if match_name else ""

            grp = default_group
            load_rep = True
            is_param = False

            grp_m = re.search(r'\[group=([^\]]+)\]', params_str, re.IGNORECASE)
            if grp_m:
                grp = grp_m.group(1).strip()

            load_m = re.search(r'\[load=(true|false)\]', params_str, re.IGNORECASE)
            if load_m:
                load_rep = load_m.group(1).lower() == "true"

            param_m = re.search(r'\[param=(true|false)\]', params_str, re.IGNORECASE)
            if param_m:
                is_param = param_m.group(1).lower() == "true"
                if not load_m:
                    load_rep = False

            if not is_param and "IsParameterQuery=true" in body.replace(" ", ""):
                is_param = True
                if not load_m:
                    load_rep = False

            queries.append(QueryItem(
                name=q_name,
                formula=body,
                load_to_report=load_rep,
                is_parameter_query=is_param,
                group=grp,
            ))
        return MashupPackage.from_flat_queries(queries)

    # Single Query fallback
    formula = m_code.strip()
    is_param = "IsParameterQuery=true" in formula.replace(" ", "")
    load_rep = load_to_report if load_to_report is not None else not is_param

    queries.append(QueryItem(
        name=default_name,
        formula=formula,
        load_to_report=load_rep,
        is_parameter_query=is_param,
        group=default_group,
    ))
    return MashupPackage.from_flat_queries(queries)


# ==============================================================================
# Human-Readable Serializers (YAML, JSON, Folder)
# ==============================================================================

def to_yaml_str(package: MashupPackage) -> str:
    """
    Serializes a MashupPackage into clean, human-readable YAML without requiring PyYAML.
    Uses multi-line block scalars ('|') for formulas so M code is easily editable.
    """
    lines: List[str] = [
        "# Power Query Mashup Definition",
        "# Edit this file and run 'pq-clip copy' to inject it back into your clipboard as a paste-ready object.",
        "---",
        "metadata:",
        f"  client: {package.metadata.client}",
        f"  version: {package.metadata.version}",
        f"  min_version: {package.metadata.min_version}",
        f"  culture: {package.metadata.culture}",
        f"  safe_combine: {'true' if package.metadata.safe_combine else 'false'}",
        "items:",
    ]

    def _render_yaml_query(q: QueryItem, indent: str):
        lines.append(f"{indent}- name: {json.dumps(q.name)}")
        lines.append(f"{indent}  load_to_report: {'true' if q.load_to_report else 'false'}")
        lines.append(f"{indent}  is_parameter_query: {'true' if q.is_parameter_query else 'false'}")
        if q.is_direct_query:
            lines.append(f"{indent}  is_direct_query: true")
        if q.description:
            lines.append(f"{indent}  description: {json.dumps(q.description)}")
        if q.group:
            lines.append(f"{indent}  group: {json.dumps(q.group)}")

        lines.append(f"{indent}  formula: |")
        formula_lines = q.formula.splitlines()
        for fl in formula_lines:
            lines.append(f"{indent}    {fl}")
        if not formula_lines:
            lines.append(f"{indent}    ")

    def _render_yaml_items(items: List[Union[QueryItem, QueryGroup]], indent: str):
        for it in items:
            if isinstance(it, QueryItem):
                _render_yaml_query(it, indent)
            elif isinstance(it, QueryGroup):
                lines.append(f"{indent}- group: {json.dumps(it.name)}")
                if it.description:
                    lines.append(f"{indent}  description: {json.dumps(it.description)}")
                lines.append(f"{indent}  items:")
                _render_yaml_items(it.items, indent + "    ")

    _render_yaml_items(package.items, "  ")
    return "\n".join(lines) + "\n"


def from_yaml_or_json(content: str) -> MashupPackage:
    """
    Parses either JSON or YAML into a MashupPackage.
    Attempts PyYAML if installed; falls back to standard JSON parser.
    """
    clean = content.strip()
    # Try parsing as JSON first
    if clean.startswith("{"):
        data = json.loads(clean)
        return MashupPackage.from_dict(data)

    # Try PyYAML if available
    try:
        import yaml
        data = yaml.safe_load(clean)
        if isinstance(data, dict):
            return MashupPackage.from_dict(data)
    except ImportError:
        pass

    # Basic fallback YAML parser for our generated structure
    return _parse_simple_yaml(clean)


def _parse_simple_yaml(content: str) -> MashupPackage:
    """
    Zero-dependency pure-Python parser for the structured YAML format used by MashupPackage.
    Handles dicts, lists, indentation hierarchies, and multi-line block scalars ('|').
    """
    try:
        import yaml
        data = yaml.safe_load(content)
        if isinstance(data, dict):
            return MashupPackage.from_dict(data)
    except Exception:
        pass

    # Built-in lightweight parser
    lines = content.splitlines()
    data: Dict[str, Any] = {}
    
    # Pre-process lines into tokens with indent level
    tokens = []
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or stripped == "---":
            i += 1
            continue

        indent = len(line) - len(line.lstrip(" "))
        
        # Check for multi-line block scalar: "key: |"
        if stripped.endswith(": |"):
            key = stripped[:-3].strip()
            if key.startswith("- "):
                is_list_item = True
                key = key[2:].strip()
            else:
                is_list_item = False

            scalar_lines = []
            scalar_indent = None
            i += 1
            while i < len(lines):
                next_line = lines[i]
                next_stripped = next_line.strip()
                if not next_stripped:
                    scalar_lines.append("")
                    i += 1
                    continue
                next_indent = len(next_line) - len(next_line.lstrip(" "))
                if scalar_indent is None:
                    if next_indent > indent:
                        scalar_indent = next_indent
                    else:
                        break
                elif next_indent < scalar_indent:
                    break
                scalar_lines.append(next_line[scalar_indent:])
                i += 1
            tokens.append((indent, key, "\n".join(scalar_lines), is_list_item, True))
            continue

        # Normal line: key: value or - key: value or - key:
        is_list_item = stripped.startswith("- ")
        line_content = stripped[2:] if is_list_item else stripped

        if ":" in line_content:
            parts = line_content.split(":", 1)
            k = parts[0].strip()
            v = parts[1].strip()
            # Parse simple scalar value
            parsed_v = None
            if v != "":
                if (v.startswith('"') and v.endswith('"')) or (v.startswith("'") and v.endswith("'")):
                    parsed_v = json.loads(v) if v.startswith('"') else v[1:-1]
                elif v.lower() == "true":
                    parsed_v = True
                elif v.lower() == "false":
                    parsed_v = False
                elif v.isdigit():
                    parsed_v = int(v)
                else:
                    parsed_v = v
            tokens.append((indent, k, parsed_v, is_list_item, False))
        else:
            tokens.append((indent, line_content, None, is_list_item, False))
        i += 1

    # Reconstruct data structure from tokens using a recursive parse
    def parse_tokens(tok_list, base_indent=0):
        if not tok_list:
            return None
        is_seq = tok_list[0][3]  # is_list_item

        if is_seq:
            result_list = []
            curr_item_tokens = []
            for tok in tok_list:
                indent, k, v, is_item, is_block = tok
                if is_item and curr_item_tokens and indent == base_indent:
                    result_list.append(parse_item(curr_item_tokens, base_indent))
                    curr_item_tokens = [tok]
                else:
                    curr_item_tokens.append(tok)
            if curr_item_tokens:
                result_list.append(parse_item(curr_item_tokens, base_indent))
            return result_list
        else:
            result_dict = {}
            idx = 0
            while idx < len(tok_list):
                indent, k, v, is_item, is_block = tok_list[idx]
                if v is not None:
                    result_dict[k] = v
                    idx += 1
                else:
                    # Gather nested tokens
                    nested = []
                    sub_idx = idx + 1
                    while sub_idx < len(tok_list) and tok_list[sub_idx][0] > indent:
                        nested.append(tok_list[sub_idx])
                        sub_idx += 1
                    if nested:
                        sub_indent = nested[0][0]
                        result_dict[k] = parse_tokens(nested, sub_indent)
                    else:
                        result_dict[k] = None
                    idx = sub_idx
            return result_dict

    def parse_item(item_tokens, base_indent):
        # Parses a single list item which might be a dictionary
        first = item_tokens[0]
        # Treat first token as a dict entry
        dict_tokens = [(first[0], first[1], first[2], False, first[4])] + item_tokens[1:]
        return parse_tokens(dict_tokens, base_indent)

    parsed_obj = parse_tokens(tokens, 0)
    if isinstance(parsed_obj, dict):
        return MashupPackage.from_dict(parsed_obj)
    raise ValueError("Failed to parse YAML content into MashupPackage dictionary.")


def export_to_folder(package: MashupPackage, target_dir: Union[str, Path]):
    """
    Exports a MashupPackage into a folder structure of individual `.pq` files,
    with subdirectories matching query groups/folders and a `manifest.json`.
    """
    out_path = Path(target_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    manifest_queries: List[Dict[str, Any]] = []

    for q in package.all_queries():
        # Sanitize folder path
        if q.group:
            folder = out_path / q.group.strip("/\\")
        else:
            folder = out_path
        folder.mkdir(parents=True, exist_ok=True)

        # File name
        safe_filename = "".join(c for c in q.name if c.isalnum() or c in " ._-").strip() or "Query"
        pq_file = folder / f"{safe_filename}.pq"

        # Write M formula
        with open(pq_file, "w", encoding="utf-8") as f:
            f.write(q.formula)

        manifest_queries.append({
            "name": q.name,
            "file": str(pq_file.relative_to(out_path)),
            "group": q.group,
            "description": q.description,
            "load_to_report": q.load_to_report,
            "is_parameter_query": q.is_parameter_query,
            "is_direct_query": q.is_direct_query,
        })

    manifest = {
        "metadata": package.metadata.to_dict(),
        "queries": manifest_queries,
    }
    with open(out_path / "manifest.json", "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2)


def import_from_folder(source_dir: Union[str, Path]) -> MashupPackage:
    """
    Imports a MashupPackage from a folder of `.pq` files with a `manifest.json`,
    or discovers all `.pq` files in the directory tree using folder hierarchy.
    """
    src_path = Path(source_dir)
    manifest_path = src_path / "manifest.json"

    if manifest_path.exists():
        with open(manifest_path, "r", encoding="utf-8") as f:
            manifest = json.load(f)
        meta = MashupMetadata.from_dict(manifest.get("metadata", {}))
        queries: List[QueryItem] = []
        for q_entry in manifest.get("queries", []):
            q_file = src_path / q_entry["file"]
            formula = q_file.read_text(encoding="utf-8") if q_file.exists() else ""
            queries.append(QueryItem(
                name=q_entry["name"],
                formula=formula,
                description=q_entry.get("description", ""),
                load_to_report=q_entry.get("load_to_report", True),
                is_parameter_query=q_entry.get("is_parameter_query", False),
                is_direct_query=q_entry.get("is_direct_query", False),
                group=q_entry.get("group", ""),
            ))
        return MashupPackage.from_flat_queries(queries, meta)

    # Auto-discovery mode: scan all .pq or .m files in directory tree
    queries: List[QueryItem] = []
    for file_path in src_path.rglob("*"):
        if file_path.suffix.lower() in [".pq", ".m"]:
            rel_folder = file_path.parent.relative_to(src_path)
            grp_name = str(rel_folder).replace("\\", "/") if str(rel_folder) != "." else ""
            q_name = file_path.stem
            formula = file_path.read_text(encoding="utf-8")
            is_param = "IsParameterQuery=true" in formula.replace(" ", "")
            queries.append(QueryItem(
                name=q_name,
                formula=formula,
                load_to_report=not is_param,
                is_parameter_query=is_param,
                group=grp_name,
            ))
    return MashupPackage.from_flat_queries(queries)

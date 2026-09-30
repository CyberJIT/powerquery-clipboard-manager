#!/usr/bin/env python3
"""
Power Query Clipboard Manager (pq-clip) - Standalone Zero-Dependency Tool
Works natively on macOS and Windows without requiring any pip packages.

Features:
- inspect:      Inspect clipboard for 'Microsoft Mashup Format' and display query tree
- save:         Store copied queries from clipboard with metadata to YAML, JSON, XML, or folder of .pq files
- copy:         Load stored queries with metadata and inject back into clipboard as paste-ready objects
- scaffold:     Convert pure M code into metadata skeleton with auto-detection of parameters and groups
- export-dir:   Unpack a mashup definition file into a structured directory of .pq files
- import-dir:   Pack a structured directory of .pq files into a single mashup definition file
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import sys
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

MASHUP_NAMESPACE = "http://schemas.microsoft.com/DataMashup"
MASHUP_FORMAT_NAME = "Microsoft Mashup Format"
MACOS_MASHUP_ALT = "com.microsoft.mashup-format"


# ==============================================================================
# Domain Models
# ==============================================================================

@dataclass
class MashupMetadata:
    """Represents application and environment metadata for Power Query."""
    client: str = "PBIDesktop"
    version: str = "2.128.0.0"
    min_version: str = "2.25.0.0"
    culture: str = "en-US"
    safe_combine: bool = True

    def to_dict(self) -> Dict[str, Any]:
        return {
            "client": self.client,
            "version": self.version,
            "min_version": self.min_version,
            "culture": self.culture,
            "safe_combine": self.safe_combine,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> MashupMetadata:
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
        formula = data.get("formula", "").strip()
        is_param = data.get("is_parameter_query", False)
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
        return {
            "metadata": self.metadata.to_dict(),
            "items": [item.to_dict() for item in self.items],
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> MashupPackage:
        meta = MashupMetadata.from_dict(data.get("metadata", {}))
        raw_items = data.get("items", [])
        parsed_items: List[Union[QueryItem, QueryGroup]] = []

        def _parse_item(item_data: Dict[str, Any], current_group: str = "") -> Union[QueryItem, QueryGroup]:
            if "group" in item_data and "items" in item_data:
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
    clean_xml = xml_content.strip()
    if clean_xml.startswith("\ufeff"):
        clean_xml = clean_xml[1:]

    root = ET.fromstring(clean_xml)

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
    queries = package.all_queries()
    if not queries:
        return ""
    if len(queries) == 1:
        return queries[0].formula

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
    return val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def escape_xml_text(val: str) -> str:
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
    queries: List[QueryItem] = []

    # Section syntax: section Section1; shared Q1 = ...;
    section_pattern = re.compile(
        r'shared\s+([A-Za-z0-9_#"\s]+?)\s*=\s*(.*?)(?=;\s*shared|\s*;\s*\Z)',
        re.DOTALL | re.MULTILINE
    )
    section_matches = list(section_pattern.finditer(m_code))

    if section_matches:
        for match in section_matches:
            raw_name = match.group(1).strip()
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

    # Comment header annotations: // @Query: Name [group=Folder] [load=false]
    comment_split = re.split(r'(?m)^//\s*@Query:\s*', m_code)
    if len(comment_split) > 1:
        for chunk in comment_split:
            chunk = chunk.strip()
            if not chunk:
                continue
            lines = chunk.splitlines()
            header_line = lines[0].strip()
            body = "\n".join(lines[1:]).strip()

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
# Serializers
# ==============================================================================

def to_yaml_str(package: MashupPackage) -> str:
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
    clean = content.strip()
    if clean.startswith("{"):
        data = json.loads(clean)
        return MashupPackage.from_dict(data)

    try:
        import yaml
        data = yaml.safe_load(clean)
        if isinstance(data, dict):
            return MashupPackage.from_dict(data)
    except Exception:
        pass

    return _parse_simple_yaml(clean)


def _parse_simple_yaml(content: str) -> MashupPackage:
    lines = content.splitlines()
    tokens = []
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or stripped == "---":
            i += 1
            continue

        indent = len(line) - len(line.lstrip(" "))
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

        is_list_item = stripped.startswith("- ")
        line_content = stripped[2:] if is_list_item else stripped

        if ":" in line_content:
            parts = line_content.split(":", 1)
            k = parts[0].strip()
            v = parts[1].strip()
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

    def parse_tokens(tok_list, base_indent=0):
        if not tok_list:
            return None
        is_seq = tok_list[0][3]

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
        first = item_tokens[0]
        dict_tokens = [(first[0], first[1], first[2], False, first[4])] + item_tokens[1:]
        return parse_tokens(dict_tokens, base_indent)

    parsed_obj = parse_tokens(tokens, 0)
    if isinstance(parsed_obj, dict):
        return MashupPackage.from_dict(parsed_obj)
    raise ValueError("Failed to parse YAML content into MashupPackage dictionary.")


def export_to_folder(package: MashupPackage, target_dir: Union[str, Path]):
    out_path = Path(target_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    manifest_queries: List[Dict[str, Any]] = []
    for q in package.all_queries():
        folder = out_path / q.group.strip("/\\") if q.group else out_path
        folder.mkdir(parents=True, exist_ok=True)

        safe_filename = "".join(c for c in q.name if c.isalnum() or c in " ._-").strip() or "Query"
        pq_file = folder / f"{safe_filename}.pq"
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


# ==============================================================================
# Native Clipboard Implementations
# ==============================================================================

class ClipboardProvider:
    def read_mashup(self) -> Optional[str]:
        raise NotImplementedError

    def read_text(self) -> Optional[str]:
        raise NotImplementedError

    def write(self, mashup_xml: str, plain_text: str) -> bool:
        raise NotImplementedError

    def available_formats(self) -> List[str]:
        raise NotImplementedError


class WindowsClipboardProvider(ClipboardProvider):
    def __init__(self):
        import ctypes
        self.ctypes = ctypes
        self.user32 = ctypes.windll.user32
        self.kernel32 = ctypes.windll.kernel32

        self.CF_UNICODETEXT = 13
        self.GMEM_MOVEABLE = 0x0002
        self.format_mashup = self.user32.RegisterClipboardFormatW(MASHUP_FORMAT_NAME)

    def _open(self) -> bool:
        return bool(self.user32.OpenClipboard(None))

    def _close(self):
        self.user32.CloseClipboard()

    def available_formats(self) -> List[str]:
        formats: List[str] = []
        if not self._open():
            return formats
        try:
            fmt = self.user32.EnumClipboardFormats(0)
            while fmt:
                name_buf = self.ctypes.create_unicode_buffer(256)
                if self.user32.GetClipboardFormatNameW(fmt, name_buf, 256) > 0:
                    formats.append(name_buf.value)
                elif fmt == self.CF_UNICODETEXT:
                    formats.append("CF_UNICODETEXT")
                elif fmt == 1:
                    formats.append("CF_TEXT")
                else:
                    formats.append(f"Format({fmt})")
                fmt = self.user32.EnumClipboardFormats(fmt)
        finally:
            self._close()
        return formats

    def read_mashup(self) -> Optional[str]:
        if not self._open():
            return None
        try:
            h_data = self.user32.GetClipboardData(self.format_mashup)
            if not h_data:
                return None
            p_data = self.kernel32.GlobalLock(h_data)
            if not p_data:
                return None
            try:
                size = self.kernel32.GlobalSize(h_data)
                raw_bytes = self.ctypes.string_at(p_data, size)
                null_pos = raw_bytes.find(b"\x00")
                if null_pos != -1:
                    raw_bytes = raw_bytes[:null_pos]

                try:
                    return raw_bytes.decode("utf-8")
                except UnicodeDecodeError:
                    return raw_bytes.decode("utf-16")
            finally:
                self.kernel32.GlobalUnlock(h_data)
        finally:
            self._close()

    def read_text(self) -> Optional[str]:
        if not self._open():
            return None
        try:
            h_data = self.user32.GetClipboardData(self.CF_UNICODETEXT)
            if not h_data:
                return None
            p_data = self.kernel32.GlobalLock(h_data)
            if not p_data:
                return None
            try:
                size = self.kernel32.GlobalSize(h_data)
                raw_bytes = self.ctypes.string_at(p_data, size)
                return raw_bytes.decode("utf-16le").split("\x00")[0]
            finally:
                self.kernel32.GlobalUnlock(h_data)
        finally:
            self._close()

    def write(self, mashup_xml: str, plain_text: str) -> bool:
        if not self._open():
            return False
        try:
            self.user32.EmptyClipboard()

            xml_bytes = mashup_xml.encode("utf-8") + b"\x00"
            h_mashup = self.kernel32.GlobalAlloc(self.GMEM_MOVEABLE, len(xml_bytes))
            if h_mashup:
                p_mashup = self.kernel32.GlobalLock(h_mashup)
                self.ctypes.memmove(p_mashup, xml_bytes, len(xml_bytes))
                self.kernel32.GlobalUnlock(h_mashup)
                self.user32.SetClipboardData(self.format_mashup, h_mashup)

            txt_bytes = (plain_text + "\x00").encode("utf-16le")
            h_text = self.kernel32.GlobalAlloc(self.GMEM_MOVEABLE, len(txt_bytes))
            if h_text:
                p_text = self.kernel32.GlobalLock(h_text)
                self.ctypes.memmove(p_text, txt_bytes, len(txt_bytes))
                self.kernel32.GlobalUnlock(h_text)
                self.user32.SetClipboardData(self.CF_UNICODETEXT, h_text)

            return True
        finally:
            self._close()


class MacOSClipboardProvider(ClipboardProvider):
    def __init__(self):
        import ctypes
        import ctypes.util

        self.ctypes = ctypes
        self.objc = ctypes.cdll.LoadLibrary(ctypes.util.find_library("objc"))
        self.appkit = ctypes.cdll.LoadLibrary(ctypes.util.find_library("AppKit"))

        self.objc.objc_getClass.restype = ctypes.c_void_p
        self.objc.objc_getClass.argtypes = [ctypes.c_char_p]
        self.objc.sel_registerName.restype = ctypes.c_void_p
        self.objc.sel_registerName.argtypes = [ctypes.c_char_p]

        self.NSPasteboard = self.objc.objc_getClass(b"NSPasteboard")
        self.NSString = self.objc.objc_getClass(b"NSString")

    def _msg_send(self, obj, sel_name: str, restype=None, argtypes=None, *args):
        sel = self.objc.sel_registerName(sel_name.encode("utf-8"))
        func = self.objc.objc_msgSend
        func.restype = restype or self.ctypes.c_void_p
        func.argtypes = [self.ctypes.c_void_p, self.ctypes.c_void_p] + (argtypes or [])
        return func(obj, sel, *args)

    def _nsstring(self, py_str: str):
        b = py_str.encode("utf-8")
        return self._msg_send(
            self.NSString, "stringWithUTF8String:",
            self.ctypes.c_void_p, [self.ctypes.c_char_p], b
        )

    def _py_string(self, ns_str) -> Optional[str]:
        if not ns_str:
            return None
        res = self._msg_send(ns_str, "UTF8String", self.ctypes.c_char_p)
        return res.decode("utf-8") if res else None

    def _get_pb(self):
        return self._msg_send(self.NSPasteboard, "generalPasteboard")

    def available_formats(self) -> List[str]:
        pb = self._get_pb()
        types_arr = self._msg_send(pb, "types")
        if not types_arr:
            return []
        count = self._msg_send(types_arr, "count", self.ctypes.c_ulong)
        formats: List[str] = []
        for i in range(count):
            item = self._msg_send(
                types_arr, "objectAtIndex:",
                self.ctypes.c_void_p, [self.ctypes.c_ulong], i
            )
            val = self._py_string(item)
            if val:
                formats.append(val)
        return formats

    def read_mashup(self) -> Optional[str]:
        pb = self._get_pb()
        for fmt in [MASHUP_FORMAT_NAME, MACOS_MASHUP_ALT]:
            t = self._nsstring(fmt)
            ns_str = self._msg_send(
                pb, "stringForType:",
                self.ctypes.c_void_p, [self.ctypes.c_void_p], t
            )
            val = self._py_string(ns_str)
            if val and "<Mashup" in val:
                return val
        return None

    def read_text(self) -> Optional[str]:
        pb = self._get_pb()
        for fmt in ["public.utf8-plain-text", "NSStringPboardType"]:
            t = self._nsstring(fmt)
            ns_str = self._msg_send(
                pb, "stringForType:",
                self.ctypes.c_void_p, [self.ctypes.c_void_p], t
            )
            val = self._py_string(ns_str)
            if val:
                return val
        return None

    def write(self, mashup_xml: str, plain_text: str) -> bool:
        pb = self._get_pb()
        self._msg_send(pb, "clearContents", self.ctypes.c_long)

        custom_mashup = self._nsstring(MASHUP_FORMAT_NAME)
        alt_mashup = self._nsstring(MACOS_MASHUP_ALT)
        text_type = self._nsstring("public.utf8-plain-text")

        xml_ns = self._nsstring(mashup_xml)
        txt_ns = self._nsstring(plain_text)

        ok1 = self._msg_send(
            pb, "setString:forType:",
            self.ctypes.c_bool,
            [self.ctypes.c_void_p, self.ctypes.c_void_p],
            xml_ns, custom_mashup
        )
        self._msg_send(
            pb, "setString:forType:",
            self.ctypes.c_bool,
            [self.ctypes.c_void_p, self.ctypes.c_void_p],
            xml_ns, alt_mashup
        )
        ok2 = self._msg_send(
            pb, "setString:forType:",
            self.ctypes.c_bool,
            [self.ctypes.c_void_p, self.ctypes.c_void_p],
            txt_ns, text_type
        )
        return bool(ok1 and ok2)


def get_clipboard() -> ClipboardProvider:
    system = platform.system()
    if system == "Windows":
        return WindowsClipboardProvider()
    elif system == "Darwin":
        return MacOSClipboardProvider()
    else:
        raise OSError(f"Unsupported operating system: {system}")


# ==============================================================================
# CLI Commands
# ==============================================================================

def cmd_inspect(args: argparse.Namespace) -> int:
    cb = get_clipboard()
    formats = cb.available_formats()
    print("📋 System Clipboard Formats Available:")
    for f in formats:
        print(f"  • {f}")
    print()

    mashup_xml = cb.read_mashup()
    if not mashup_xml:
        text_content = cb.read_text()
        print("⚠️  No 'Microsoft Mashup Format' detected on clipboard.")
        if text_content and ("let" in text_content or "shared" in text_content):
            print("💡 Found plain text that resembles Power Query M code!")
            print(f"   Preview:\n   " + "\n   ".join(text_content.strip().splitlines()[:3]))
            print("\n👉 Tip: Run 'python3 standalone_pq_clip.py scaffold --clipboard --copy' to make it paste-ready!")
        return 0

    pkg = parse_mashup_xml(mashup_xml)
    print("✅ 'Microsoft Mashup Format' Detected! Paste-Ready in Power Query.")
    print(f"   Client:      {pkg.metadata.client}")
    print(f"   Version:     {pkg.metadata.version}")
    print(f"   Culture:     {pkg.metadata.culture}")
    print(f"   SafeCombine: {pkg.metadata.safe_combine}")
    print()
    print(f"📁 Queries & Groups ({len(pkg.all_queries())} total queries):")

    def _print_tree(items, indent="  "):
        for it in items:
            if hasattr(it, "formula"):
                tags = []
                if it.is_parameter_query:
                    tags.append("Param")
                if not it.load_to_report:
                    tags.append("LoadDisabled")
                if it.is_direct_query:
                    tags.append("DirectQuery")
                tag_str = f" [{', '.join(tags)}]" if tags else ""
                print(f"{indent}📄 {it.name}{tag_str}")
            else:
                print(f"{indent}📁 [{it.name}]")
                _print_tree(it.items, indent + "    ")

    _print_tree(pkg.items)
    return 0


def cmd_save(args: argparse.Namespace) -> int:
    cb = get_clipboard()
    mashup_xml = cb.read_mashup()

    if not mashup_xml:
        text = cb.read_text()
        if not text:
            print("❌ Clipboard is empty. Nothing to save.", file=sys.stderr)
            return 1
        print("ℹ️  No 'Microsoft Mashup Format' found on clipboard; parsing raw M code from plain text...")
        pkg = scaffold_from_m(text, default_name=args.default_name or "ClipboardQuery")
    else:
        pkg = parse_mashup_xml(mashup_xml)

    target = Path(args.output)
    if target.is_dir() or target.suffix == "" or args.folder:
        export_to_folder(pkg, target)
        print(f"✅ Exported {len(pkg.all_queries())} queries to directory: {target}")
        print(f"   Manifest: {target / 'manifest.json'}")
        return 0

    target.parent.mkdir(parents=True, exist_ok=True)
    suffix = target.suffix.lower()

    if suffix in [".yaml", ".yml"]:
        target.write_text(to_yaml_str(pkg), encoding="utf-8")
    elif suffix == ".json":
        target.write_text(json.dumps(pkg.to_dict(), indent=2), encoding="utf-8")
    elif suffix == ".xml":
        target.write_text(build_mashup_xml(pkg), encoding="utf-8")
    else:
        target.write_text(to_yaml_str(pkg), encoding="utf-8")

    print(f"✅ Saved {len(pkg.all_queries())} queries to {target}")
    return 0


def cmd_copy(args: argparse.Namespace) -> int:
    src = Path(args.input)
    if not src.exists():
        print(f"❌ Input path does not exist: {src}", file=sys.stderr)
        return 1

    if src.is_dir():
        pkg = import_from_folder(src)
    else:
        content = src.read_text(encoding="utf-8")
        if src.suffix.lower() == ".xml" or content.strip().startswith("<Mashup"):
            pkg = parse_mashup_xml(content)
        elif src.suffix.lower() in [".yaml", ".yml", ".json"]:
            pkg = from_yaml_or_json(content)
        elif src.suffix.lower() in [".pq", ".m"]:
            pkg = scaffold_from_m(content, default_name=src.stem)
        else:
            pkg = from_yaml_or_json(content)

    xml_data = build_mashup_xml(pkg)
    text_data = build_plain_text_m(pkg)

    cb = get_clipboard()
    ok = cb.write(xml_data, text_data)
    if ok:
        print(f"🎉 Successfully copied {len(pkg.all_queries())} queries to clipboard!")
        print("👉 Switch to Power BI Desktop, Excel, or Power Query Online and press Paste (Ctrl+V / Cmd+V).")
        return 0
    else:
        print("❌ Failed to write to system clipboard.", file=sys.stderr)
        return 1


def cmd_scaffold(args: argparse.Namespace) -> int:
    m_code = ""
    default_name = args.name or "MyQuery"

    if args.clipboard:
        cb = get_clipboard()
        m_code = cb.read_text() or ""
        if not m_code:
            print("❌ Clipboard plain text is empty.", file=sys.stderr)
            return 1
    elif args.input:
        in_path = Path(args.input)
        if in_path.is_file():
            m_code = in_path.read_text(encoding="utf-8")
            if not args.name:
                default_name = in_path.stem
        else:
            m_code = args.input
    else:
        if not sys.stdin.isatty():
            m_code = sys.stdin.read()
        else:
            print("❌ No M code provided. Specify a file, pass --clipboard, or pipe via stdin.", file=sys.stderr)
            return 1

    pkg = scaffold_from_m(
        m_code=m_code,
        default_name=default_name,
        default_group=args.group or "",
        load_to_report=args.load,
    )

    if args.copy:
        xml_data = build_mashup_xml(pkg)
        text_data = build_plain_text_m(pkg)
        cb = get_clipboard()
        cb.write(xml_data, text_data)
        print(f"🎉 Converted M code and placed {len(pkg.all_queries())} paste-ready queries directly onto clipboard!")
        print("👉 Switch to Power Query and press Paste (Ctrl+V / Cmd+V).")

    if args.output:
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        if out_path.suffix.lower() == ".json":
            out_path.write_text(json.dumps(pkg.to_dict(), indent=2), encoding="utf-8")
        elif out_path.suffix.lower() == ".xml":
            out_path.write_text(build_mashup_xml(pkg), encoding="utf-8")
        else:
            out_path.write_text(to_yaml_str(pkg), encoding="utf-8")
        print(f"📝 Metadata skeleton saved to: {out_path}")
    elif not args.copy:
        sys.stdout.write(to_yaml_str(pkg))

    return 0


def cmd_export_dir(args: argparse.Namespace) -> int:
    src = Path(args.input)
    content = src.read_text(encoding="utf-8")
    if src.suffix.lower() == ".xml" or content.strip().startswith("<Mashup"):
        pkg = parse_mashup_xml(content)
    else:
        pkg = from_yaml_or_json(content)

    export_to_folder(pkg, args.output)
    print(f"✅ Unpacked {len(pkg.all_queries())} queries into directory: {args.output}")
    return 0


def cmd_import_dir(args: argparse.Namespace) -> int:
    pkg = import_from_folder(args.input)
    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    if out_path.suffix.lower() == ".json":
        out_path.write_text(json.dumps(pkg.to_dict(), indent=2), encoding="utf-8")
    elif out_path.suffix.lower() == ".xml":
        out_path.write_text(build_mashup_xml(pkg), encoding="utf-8")
    else:
        out_path.write_text(to_yaml_str(pkg), encoding="utf-8")

    print(f"✅ Packed {len(pkg.all_queries())} queries from {args.input} into: {out_path}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="standalone_pq_clip.py",
        description="Power Query Clipboard Manager: Store, scaffold, and inject paste-ready queries for Power BI & Excel.",
    )
    subparsers = parser.add_subparsers(dest="command", help="Available subcommands")

    subparsers.add_parser("inspect", help="Inspect current clipboard for Power Query mashup data and formats")

    p_save = subparsers.add_parser("save", help="Save queries from clipboard into a user-readable file or directory")
    p_save.add_argument("output", help="Output file (.yaml, .json, .xml) or directory")
    p_save.add_argument("--default-name", help="Default query name if parsing plain text")
    p_save.add_argument("--folder", action="store_true", help="Force saving as a directory of .pq files")

    p_copy = subparsers.add_parser("copy", help="Load queries from file or folder and put paste-ready objects on clipboard")
    p_copy.add_argument("input", help="Input file (.yaml, .json, .xml, .pq) or directory")

    p_scaffold = subparsers.add_parser("scaffold", help="Generate metadata skeleton from pure M code")
    p_scaffold.add_argument("input", nargs="?", help="Input .pq/.m file or raw M code string")
    p_scaffold.add_argument("-c", "--clipboard", action="store_true", help="Read M code from clipboard text")
    p_scaffold.add_argument("-o", "--output", help="Save skeleton to file (.yaml, .json, .xml)")
    p_scaffold.add_argument("-n", "--name", help="Query name")
    p_scaffold.add_argument("-g", "--group", help="Folder/group name (e.g. 'Staging' or 'Dims/Geo')")
    p_scaffold.add_argument("--load", type=lambda x: x.lower() == 'true', default=None, help="Set load_to_report (true/false)")
    p_scaffold.add_argument("--copy", action="store_true", help="Immediately place paste-ready object on clipboard")

    p_exp = subparsers.add_parser("export-dir", help="Export mashup definition file to a folder of .pq files")
    p_exp.add_argument("input", help="Source mashup file (.yaml, .json, .xml)")
    p_exp.add_argument("output", help="Target output directory")

    p_imp = subparsers.add_parser("import-dir", help="Import a folder of .pq files into a single mashup file")
    p_imp.add_argument("input", help="Source directory containing .pq files")
    p_imp.add_argument("output", help="Target output mashup file (.yaml, .json, .xml)")

    return parser


def main(args=None):
    parser = build_parser()
    parsed = parser.parse_args(args)
    if not parsed.command:
        parser.print_help()
        return 0

    commands = {
        "inspect": cmd_inspect,
        "save": cmd_save,
        "copy": cmd_copy,
        "scaffold": cmd_scaffold,
        "export-dir": cmd_export_dir,
        "import-dir": cmd_import_dir,
    }
    func = commands.get(parsed.command)
    if func:
        return func(parsed)
    return 1


if __name__ == "__main__":
    sys.exit(main())

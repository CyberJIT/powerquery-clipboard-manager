"""
Command Line Interface for Power Query Clipboard Manager (pq-clip).
Provides commands to inspect, save, copy, scaffold, and convert Power Query mashup data.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Optional

from .clipboard import get_clipboard
from .core import (
    MashupPackage,
    build_mashup_xml,
    build_plain_text_m,
    export_to_folder,
    from_yaml_or_json,
    import_from_folder,
    parse_mashup_xml,
    scaffold_from_m,
    to_yaml_str,
)


def cmd_inspect(args: argparse.Namespace) -> int:
    """Inspects clipboard contents and displays structured metadata if Mashup format is found."""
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
            print(f"   Preview (first 3 lines):\n   " + "\n   ".join(text_content.strip().splitlines()[:3]))
            print("\n👉 Tip: Run 'pq-clip scaffold --clipboard --copy' to convert this plain M code into a paste-ready object!")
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
            if hasattr(it, "formula"):  # QueryItem
                tags = []
                if it.is_parameter_query:
                    tags.append("Param")
                if not it.load_to_report:
                    tags.append("LoadDisabled")
                if it.is_direct_query:
                    tags.append("DirectQuery")
                tag_str = f" [{', '.join(tags)}]" if tags else ""
                print(f"{indent}📄 {it.name}{tag_str}")
            else:  # QueryGroup
                print(f"{indent}📁 [{it.name}]")
                _print_tree(it.items, indent + "    ")

    _print_tree(pkg.items)
    return 0


def cmd_save(args: argparse.Namespace) -> int:
    """Reads clipboard and saves queries and metadata to a user-readable file or folder."""
    cb = get_clipboard()
    mashup_xml = cb.read_mashup()

    if not mashup_xml:
        text = cb.read_text()
        if not text:
            print("❌ Clipboard is empty. Nothing to save.", file=sys.stderr)
            return 1
        print("ℹ️  No 'Microsoft Mashup Format' found on clipboard; parsing raw M code from clipboard text...")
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
        # Default to YAML
        target.write_text(to_yaml_str(pkg), encoding="utf-8")

    print(f"✅ Saved {len(pkg.all_queries())} queries to {target}")
    return 0


def cmd_copy(args: argparse.Namespace) -> int:
    """Loads a mashup definition file or folder and injects it into the clipboard as a paste-ready object."""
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
        print("👉 You can now switch to Power BI Desktop, Excel, or Power Query Online and press Paste (Ctrl+V / Cmd+V).")
        return 0
    else:
        print("❌ Failed to write to system clipboard.", file=sys.stderr)
        return 1


def cmd_scaffold(args: argparse.Namespace) -> int:
    """Takes pure M code and generates the metadata skeleton, with optional immediate copy."""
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
        # Print YAML skeleton to stdout
        sys.stdout.write(to_yaml_str(pkg))

    return 0


def cmd_export_dir(args: argparse.Namespace) -> int:
    """Unpacks a Mashup file (.yaml, .json, .xml) into a folder of .pq files."""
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
    """Packs a folder of .pq files and manifest into a single Mashup definition file."""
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
        prog="pq-clip",
        description="Power Query Clipboard Manager: Store, scaffold, and inject paste-ready queries for Power BI & Excel.",
    )
    subparsers = parser.add_subparsers(dest="command", help="Available subcommands")

    # inspect
    subparsers.add_parser("inspect", help="Inspect current clipboard for Power Query mashup data and formats")

    # save
    p_save = subparsers.add_parser("save", help="Save queries from clipboard into a user-readable file or directory")
    p_save.add_argument("output", help="Output file (.yaml, .json, .xml) or directory")
    p_save.add_argument("--default-name", help="Default query name if parsing plain text")
    p_save.add_argument("--folder", action="store_true", help="Force saving as a directory of .pq files")

    # copy
    p_copy = subparsers.add_parser("copy", help="Load queries from file or folder and put paste-ready objects on clipboard")
    p_copy.add_argument("input", help="Input file (.yaml, .json, .xml, .pq) or directory")

    # scaffold
    p_scaffold = subparsers.add_parser("scaffold", help="Generate metadata skeleton from pure M code")
    p_scaffold.add_argument("input", nargs="?", help="Input .pq/.m file or raw M code string")
    p_scaffold.add_argument("-c", "--clipboard", action="store_true", help="Read M code from clipboard text")
    p_scaffold.add_argument("-o", "--output", help="Save skeleton to file (.yaml, .json, .xml)")
    p_scaffold.add_argument("-n", "--name", help="Query name")
    p_scaffold.add_argument("-g", "--group", help="Folder/group name (e.g. 'Staging' or 'Dims/Geo')")
    p_scaffold.add_argument("--load", type=lambda x: x.lower() == 'true', default=None, help="Set load_to_report (true/false)")
    p_scaffold.add_argument("--copy", action="store_true", help="Immediately place paste-ready object on clipboard")

    # export-dir
    p_exp = subparsers.add_parser("export-dir", help="Export mashup definition file to a folder of .pq files")
    p_exp.add_argument("input", help="Source mashup file (.yaml, .json, .xml)")
    p_exp.add_argument("output", help="Target output directory")

    # import-dir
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

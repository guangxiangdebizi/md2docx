"""Command line frontend. Conversion results and errors are JSON."""

import argparse
import json
import shutil
import sys
from pathlib import Path

from .core import Asset, ConversionError, docx_to_markdown, list_templates, markdown_to_docx


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="Markdown <-> editable Word")
    sub = parser.add_subparsers(dest="command", required=True)
    export = sub.add_parser("to-docx")
    export.add_argument("input", help="Markdown path, or - for UTF-8 stdin")
    export.add_argument("-o", "--output", help="Optional destination in addition to the published artifact")
    export.add_argument("--template", default="report", choices=[t["id"] for t in list_templates()])
    export.add_argument("--reference")
    export.add_argument("--toc-depth", type=int, choices=range(7))
    export.add_argument("--number-sections", action="store_true")
    export.add_argument("--encoding", choices=["utf-8", "gb18030"])
    export.add_argument("--asset", action="append", default=[], metavar="NAME=PATH")
    export.add_argument("--output-dir")
    reverse = sub.add_parser("to-md")
    reverse.add_argument("input")
    reverse.add_argument("-o", "--output", help="Markdown destination; media/ copied alongside it")
    reverse.add_argument("--no-bundle", action="store_true")
    reverse.add_argument("--output-dir")
    sub.add_parser("templates")
    args = parser.parse_args()
    try:
        if args.command == "templates":
            result = {"ok": True, "templates": list_templates()}
        elif args.command == "to-docx":
            assets = []
            for binding in args.asset:
                if "=" not in binding:
                    raise ConversionError("INVALID_ASSET", "Use --asset NAME=PATH.", "assets")
                name, path = binding.split("=", 1)
                assets.append(Asset(name, path=path))
            source = {"markdown": sys.stdin.read()} if args.input == "-" else {"input_path": args.input}
            result = markdown_to_docx(**source, assets=assets, template=args.template,
                                      reference_docx=args.reference, toc_depth=args.toc_depth,
                                      number_sections=args.number_sections, encoding=args.encoding,
                                      output_dir=args.output_dir)
            if args.output:
                target = Path(args.output).resolve()
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(result["artifacts"]["word"]["path"], target)
        else:
            result = docx_to_markdown(args.input, bundle=not args.no_bundle, output_dir=args.output_dir)
            if args.output:
                target = Path(args.output).resolve()
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(result["artifacts"]["markdown"]["path"], target)
                for asset in result["assets"]:
                    dest = target.parent / asset["name"]
                    dest.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(asset["path"], dest)
    except ConversionError as exc:
        result = {"ok": False, "error": {"code": exc.code, "field": exc.field, "message": str(exc)}}
    except OSError as exc:
        result = {"ok": False, "error": {"code": "IO_ERROR", "message": str(exc)}}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())

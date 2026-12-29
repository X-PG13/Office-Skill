"""Command line: render a plan, restyle a docx, or gate a file."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from office_skill.deliver import write_delivery_note
from office_skill.docx_prompt import extract_format
from office_skill.docx_restyle import restyle_docx
from office_skill.profiles import load_profile
from office_skill.render import load_plan, render_plan


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="office-skill")
    sub = parser.add_subparsers(dest="cmd", required=True)

    render = sub.add_parser("render", help="render a plan JSON to a file")
    render.add_argument("plan")
    render.add_argument("-o", "--output", required=True)
    render.add_argument("--no-note", action="store_true")

    extract = sub.add_parser(
        "extract-format", help="list docx formatting keys found in a prompt file"
    )
    extract.add_argument("prompt_file")

    restyle = sub.add_parser(
        "restyle", help="apply prompt formatting to an existing docx and keep its content"
    )
    restyle.add_argument("source")
    restyle.add_argument("-o", "--output", required=True)
    restyle.add_argument("--prompt")
    restyle.add_argument("--prompt-file")
    restyle.add_argument("--domain", default="legal")
    restyle.add_argument("--language", choices=("zh", "en"))
    restyle.add_argument("--source", action="append", default=[])
    restyle.add_argument("--no-note", action="store_true")

    gate = sub.add_parser("gate", help="run machine checks and rasterize pages")
    gate.add_argument("file")
    gate.add_argument("--plan")
    gate.add_argument("--preview-dir")
    gate.add_argument("--result")
    gate.add_argument("--typst")
    gate.add_argument("--skip-render", action="store_true")

    args = parser.parse_args(argv)
    if args.cmd == "extract-format":
        text = Path(args.prompt_file).read_text(encoding="utf-8")
        data, notes = extract_format(text)
        print(json.dumps({"format": data, "unsatisfied": notes}, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "restyle":
        prompt = _prompt_text(args.prompt, args.prompt_file)
        plan = restyle_docx(
            Path(args.source),
            Path(args.output),
            prompt,
            domain=args.domain,
            language=args.language,
            sources=[Path(item) for item in args.source],
        )
        if not args.no_note:
            write_delivery_note(plan, load_profile(plan["domain"]), Path(args.output))
        print(args.output)
        return 0
    if args.cmd == "render":
        profile_and_plan = _render(Path(args.plan), Path(args.output), note=not args.no_note)
        print(profile_and_plan)
        return 0
    from scripts.qa.gate import run_gate

    result = run_gate(
        Path(args.file),
        plan_path=Path(args.plan) if args.plan else None,
        preview_dir=Path(args.preview_dir) if args.preview_dir else None,
        typst_source=Path(args.typst) if args.typst else None,
        skip_render=args.skip_render,
    )
    payload = json.dumps(result, ensure_ascii=False, indent=2)
    if args.result:
        Path(args.result).write_text(payload + "\n", encoding="utf-8")
    else:
        print(payload)
    return 0 if result["passed"] else 1


def _prompt_text(prompt: str | None, prompt_file: str | None) -> str:
    if prompt_file:
        return Path(prompt_file).read_text(encoding="utf-8")
    if prompt:
        return prompt
    raise SystemExit("restyle needs --prompt or --prompt-file")


def _render(plan_path: Path, out_path: Path, *, note: bool) -> str:
    plan = load_plan(plan_path)
    profile = render_plan(plan, out_path)
    if note:
        written = plan if plan.get("domain") == profile["id"] else {**plan, "domain": profile["id"]}
        write_delivery_note(written, profile, out_path)
    return str(out_path)

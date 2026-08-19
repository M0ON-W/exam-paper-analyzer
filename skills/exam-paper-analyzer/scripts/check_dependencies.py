from __future__ import annotations

import argparse
import importlib.metadata
import importlib.util
import json
from pathlib import Path


INSTALL_HINT = "pip install 'openpyxl>=3.1'"


def evaluate() -> tuple[int, dict[str, object]]:
    """Return the spreadsheet runtime readiness without modifying the environment."""
    found = importlib.util.find_spec("openpyxl") is not None
    module: dict[str, object] = {"status": "PASS" if found else "BLOCKED"}
    if found:
        try:
            module["version"] = importlib.metadata.version("openpyxl")
        except importlib.metadata.PackageNotFoundError:
            module["version"] = None
        return 0, {
            "status": "PASS",
            "modules": {"openpyxl": module},
            "missing_modules": [],
            "install_hint": "",
        }
    module["version"] = None
    module["install_hint"] = INSTALL_HINT
    return 2, {
        "status": "BLOCKED",
        "modules": {"openpyxl": module},
        "missing_modules": ["openpyxl"],
        "install_hint": INSTALL_HINT,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Check the exam-paper-analyzer runtime dependency.")
    parser.add_argument("--output", type=Path, required=True, help="Path for the JSON dependency report.")
    args = parser.parse_args(argv)
    code, report = evaluate()
    try:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except OSError as exc:
        blocked = {
            "status": "BLOCKED",
            "modules": {},
            "missing_modules": [],
            "install_hint": "",
            "error": f"Cannot write output: {exc}",
        }
        print(json.dumps(blocked, ensure_ascii=False))
        return 2
    print(report["status"])
    return code


if __name__ == "__main__":
    raise SystemExit(main())

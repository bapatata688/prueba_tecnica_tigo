"""Sequential pipeline runner for the TechPro 2027 & DB Streaming analytics workflow."""

from __future__ import annotations

import argparse
import logging
import subprocess
import sys
import time
from pathlib import Path

from config import BASE_DIR

SRC_DIR = Path(__file__).resolve().parent

PIPELINE_STAGES: list[tuple[int, str, str]] = [
    (1, "01_data_quality.py", "Data quality profiling & anomaly audit"),
    (2, "02_commercial_analysis.py", "Commercial KPIs & Looker dataset generation"),
    (3, "03_sql_streaming.py", "DuckDB SQL validation & Venn diagram marking"),
    (4, "04_build_excel_dashboard.py", "Executive Excel workbook generation"),
    (5, "05_generate_charts.py", "300 DPI executive chart generation"),
    (6, "06_build_reports.py", "Executive Word & PDF report generation"),
]


def configure_logging() -> logging.Logger:
    """Configure concise stdout logging for pipeline execution."""
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-7s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    return logging.getLogger("tigo_pipeline")


def resolve_stage_script(step_num: int, preferred_name: str) -> Path:
    """Return the exact script path or fall back to matching `<step>_*.py` prefix."""
    preferred = SRC_DIR / preferred_name
    if preferred.exists():
        return preferred
    matches = sorted(SRC_DIR.glob(f"{step_num:02d}_*.py"))
    if matches:
        return matches[0]
    return preferred


def parse_args() -> argparse.Namespace:
    """Parse optional CLI execution flags."""
    parser = argparse.ArgumentParser(
        description="Run the end-to-end Prepaid Commercial Analytics pipeline (steps 01-06)."
    )
    parser.add_argument(
        "--from-step",
        type=int,
        default=1,
        choices=range(1, 7),
        help="Start execution from this step number (default: 1).",
    )
    parser.add_argument(
        "--only",
        type=int,
        nargs="+",
        choices=range(1, 7),
        help="Run only the specified step number(s).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate stage script paths and print execution plan without running.",
    )
    return parser.parse_args()


def run_stage(step_num: int, script_path: Path, description: str, logger: logging.Logger) -> float:
    """Execute a single pipeline script in a subprocess and fail fast on error."""
    if not script_path.exists():
        raise FileNotFoundError(
            f"Missing stage {step_num:02d} script: {script_path.relative_to(BASE_DIR)}"
        )

    logger.info("[Step %02d/06] Starting %-28s — %s", step_num, script_path.name, description)
    t0 = time.perf_counter()
    result = subprocess.run(
        [sys.executable, str(script_path)],
        cwd=str(BASE_DIR),
        check=False,
    )
    elapsed = time.perf_counter() - t0
    if result.returncode != 0:
        raise RuntimeError(
            f"Stage {step_num:02d} ({script_path.name}) failed with exit code {result.returncode}."
        )
    logger.info("[Step %02d/06] Completed %-27s in %.2fs", step_num, script_path.name, elapsed)
    return elapsed


def main() -> int:
    """Orchestrate sequential execution of all selected pipeline stages."""
    args = parse_args()
    logger = configure_logging()

    selected = [
        (step_num, preferred_name, desc)
        for step_num, preferred_name, desc in PIPELINE_STAGES
        if (args.only and step_num in args.only) or (not args.only and step_num >= args.from_step)
    ]

    logger.info("Project root: %s", BASE_DIR)
    logger.info("Python executable: %s", sys.executable)

    if args.dry_run:
        for step_num, preferred_name, desc in selected:
            script_path = resolve_stage_script(step_num, preferred_name)
            status = "FOUND" if script_path.exists() else "MISSING"
            logger.info("[DRY-RUN] Step %02d | %-26s | %-7s | %s", step_num, script_path.name, status, desc)
        return 0

    total_elapsed = 0.0
    try:
        for step_num, preferred_name, desc in selected:
            script_path = resolve_stage_script(step_num, preferred_name)
            total_elapsed += run_stage(step_num, script_path, desc, logger)
    except Exception as exc:
        logger.error("Pipeline aborted: %s", exc)
        return 1

    logger.info("All %d selected pipeline stage(s) succeeded in %.2fs.", len(selected), total_elapsed)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

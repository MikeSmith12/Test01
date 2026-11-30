"""Make the report:  python run_report.py"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / "src"))

from excel_report.main import main  # noqa: E402

if __name__ == "__main__":
    args = sys.argv[1:] or ["--config", str(HERE / "config.json")]
    sys.exit(main(args))

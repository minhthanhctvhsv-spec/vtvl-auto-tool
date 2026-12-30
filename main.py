"""Entry point for VTVL Auto Tool."""
import sys
from src.gui import run_gui


def main() -> int:
    run_gui()
    return 0


if __name__ == "__main__":
    sys.exit(main())

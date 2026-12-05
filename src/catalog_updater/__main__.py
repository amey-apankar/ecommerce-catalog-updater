"""Allow running `python -m catalog_updater`."""

from catalog_updater.cli import main

if __name__ == "__main__":
    raise SystemExit(main())

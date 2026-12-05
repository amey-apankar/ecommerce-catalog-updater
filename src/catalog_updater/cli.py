"""Command-line interface and pipeline orchestration."""

from __future__ import annotations

import argparse
import logging
from pathlib import Path

from catalog_updater.config import AppConfig, load_config
from catalog_updater.ingestion import load_farmer_extract, load_product_catalog
from catalog_updater.matcher import match_farmer_items
from catalog_updater.models import MatchDecision, StockMode
from catalog_updater.normalization import normalize_catalog_sku, normalize_farmer_item
from catalog_updater.reporting import export_reconciliation_report
from catalog_updater.updater import apply_catalog_updates

logger = logging.getLogger("catalog_updater")


def run_pipeline(
    config: AppConfig,
    farmer_file: Path | None = None,
    product_file: Path | None = None,
    output_product_file: Path | None = None,
    report_file: Path | None = None,
    stock_mode: StockMode | None = None,
    use_llm: bool | None = None,
    dry_run: bool = False,
) -> dict[str, int]:
    """Execute ingestion, normalization, matching, in-place update, and audit export."""
    in_farmer = farmer_file or config.paths.farmer_file
    in_product = product_file or config.paths.product_file
    out_product = output_product_file or config.paths.output_product_file
    out_report = report_file or config.paths.reconciliation_report
    active_stock_mode = stock_mode or config.stock.mode

    if use_llm is not None:
        config = config.model_copy(
            update={"matching": config.matching.model_copy(update={"use_llm": use_llm})}
        )

    logger.info("Loading Farmer Extract from %s", in_farmer)
    farmer_items, farmer_issues = load_farmer_extract(in_farmer, config.sheets.farmer_sheet)

    logger.info("Loading Product Details from %s", in_product)
    catalog_skus, catalog_issues = load_product_catalog(in_product, config.sheets.product_sheet)
    all_issues = farmer_issues + catalog_issues

    logger.info("Normalizing %d farmer rows and %d catalog SKUs", len(farmer_items), len(catalog_skus))
    norm_farmers = [normalize_farmer_item(item, config) for item in farmer_items]
    norm_catalog = [normalize_catalog_sku(sku, config) for sku in catalog_skus]

    logger.info("Matching products (use_llm=%s)", config.matching.use_llm)
    match_results = match_farmer_items(norm_farmers, norm_catalog, config)

    audit_rows = apply_catalog_updates(
        product_file=in_product,
        output_file=out_product,
        sheet_name=config.sheets.product_sheet,
        match_results=match_results,
        stock_mode=active_stock_mode,
        dry_run=dry_run,
    )

    export_reconciliation_report(
        report_path=out_report,
        farmer_file=in_farmer,
        product_file=in_product,
        output_product_file=out_product,
        stock_mode=active_stock_mode,
        use_llm=config.matching.use_llm,
        dry_run=dry_run,
        match_results=match_results,
        audit_rows=audit_rows,
        issues=all_issues,
    )

    counts = {
        "total": len(match_results),
        "auto_updated": len(audit_rows),
        "ambiguous_review": sum(1 for r in match_results if r.decision == MatchDecision.AMBIGUOUS_REVIEW),
        "unmatched": sum(1 for r in match_results if r.decision == MatchDecision.UNMATCHED),
        "issues": len(all_issues),
    }
    logger.info(
        "Completed: total=%d auto_updated=%d ambiguous=%d unmatched=%d issues=%d",
        counts["total"],
        counts["auto_updated"],
        counts["ambiguous_review"],
        counts["unmatched"],
        counts["issues"],
    )
    return counts


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="catalog-updater",
        description="Update an e-commerce Product Details Excel workbook from a Farmer Extract.",
    )
    parser.add_argument("--config", type=Path, default=Path("config.yaml"), help="Path to config.yaml")
    parser.add_argument("--farmer", type=Path, default=None, help="Override Farmer Extract Excel path")
    parser.add_argument("--product", type=Path, default=None, help="Override Product Details Excel path")
    parser.add_argument("--output-product", type=Path, default=None, help="Override updated catalog output path")
    parser.add_argument("--report", type=Path, default=None, help="Override reconciliation report path")
    parser.add_argument(
        "--stock-mode",
        choices=[m.value for m in StockMode],
        default=None,
        help="Stock increment source: count_of_pack (default) or delivered_qnty",
    )
    parser.add_argument(
        "--use-llm",
        action="store_true",
        default=None,
        help="Enable optional OpenAI tie-breaker for ambiguous or low-lexical matches",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Run matching and generate Reconciliation_Report.xlsx without writing Updated_Product_Details.xlsx",
    )
    parser.add_argument("--verbose", action="store_true", help="Enable debug logging")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    )

    cfg = load_config(args.config)
    stock_mode = StockMode(args.stock_mode) if args.stock_mode else None

    counts = run_pipeline(
        config=cfg,
        farmer_file=args.farmer,
        product_file=args.product,
        output_product_file=args.output_product,
        report_file=args.report,
        stock_mode=stock_mode,
        use_llm=True if args.use_llm else None,
        dry_run=args.dry_run,
    )
    print(
        f"Summary: {counts['auto_updated']} updated, "
        f"{counts['ambiguous_review']} manual review, "
        f"{counts['unmatched']} unmatched "
        f"(total={counts['total']}, issues={counts['issues']})."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

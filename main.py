"""
main.py — entry point for the full pipeline

COMMANDS:
    python main.py                    # full run
    python main.py --test-connection  # verify Snowflake credentials only
    python main.py --sample           # print 5 joined rows from real data

RUN ORDER (first time):
    1. python main.py --test-connection
    2. python main.py --sample
    3. python main.py
"""

import argparse
import logging
import sys

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s — %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


def cmd_test():
    from data_source.snowflake_client import SnowflakeClient
    SnowflakeClient().test_connection()


def cmd_sample():
    from data_source.snowflake_client import SnowflakeClient
    from data_source.queries import q_fetch_all
    df = SnowflakeClient().query(q_fetch_all(7))
    print(f"\nShape: {df.shape}")
    print(df.head(5).to_string())
    print()


def cmd_run():
    from data_source.snowflake_client import SnowflakeClient
    from analytics.analyzer import Analyzer
    from ai_engine.claude_client import ClaudeClient
    from reporting.report_generator import ReportGenerator
    from reporting.red_client import RedClient

    # 1. verify connection
    if not SnowflakeClient().test_connection():
        logger.error("Cannot connect to Snowflake. Check credentials.")
        sys.exit(1)

    # 2. fetch all data once
    analyzer    = Analyzer(days=30)
    df          = analyzer.fetch()
    feature_ids = analyzer.get_feature_ids(df)
    logger.info(f"Features to process: {len(feature_ids)}")

    claude  = ClaudeClient()
    gen     = ReportGenerator()
    red     = RedClient()
    reports = []

    # 3. loop over each feature
    for fid in feature_ids:
        logger.info(f"Processing: {fid}")
        fdf = df[df["feature_id"] == fid].copy()

        # build summary for Claude
        kpis    = analyzer.build_summary_kpis(fdf)
        summary = analyzer.build_claude_summary(fdf, kpis)

        # get Claude recommendations
        recs = claude.get_recommendations(summary)

        # build Excel workbook
        path = gen.build_feature_workbook(analyzer, fdf, recs)
        reports.append(path)

        # deliver via RED
        red.deliver(path, title=f"GenAI Report — {fid}")

    # 4. build master summary workbook
    summary_path = gen.build_summary_workbook(analyzer, df)
    red.deliver(summary_path, title="GenAI Analytics — All Features Summary")

    logger.info(f"Done. {len(reports)} feature workbooks + 1 summary workbook saved to: {gen.outdir}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Sprinklr GenAI Analytics")
    parser.add_argument("--test-connection", action="store_true")
    parser.add_argument("--sample",          action="store_true")
    args = parser.parse_args()

    if args.test_connection: cmd_test()
    elif args.sample:        cmd_sample()
    else:                    cmd_run()

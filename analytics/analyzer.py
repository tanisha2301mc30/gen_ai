# Fetches data once from Snowflake, splits by FEATURE_ID, builds all analysis DataFrames in pandas

import logging
import pandas as pd
from data_source.snowflake_client import SnowflakeClient
from data_source.queries import q_fetch_all

logger = logging.getLogger(__name__)

class Analyzer:

    def __init__(self, days: int = 30):
        self.days = days
        self.client = SnowflakeClient()

    def fetch(self) -> pd.DataFrame:
        logger.info(f"Fetching last {self.days} days from MERGED_DATA...")
        df = self.client.query(q_fetch_all(self.days))
        logger.info(f"Fetched {len(df):,} rows | {df['feature_id'].nunique()} features")
        return df

    def get_feature_ids(self, df: pd.DataFrame) -> list[str]:
        # Features sorted by total cost descending — most expensive first
        return (
            df.groupby("feature_id")["total_cost"]
            .sum()
            .sort_values(ascending=False)
            .index.tolist()
        )

    def build_summary_kpis(self, df: pd.DataFrame) -> dict:
        return {
            "feature_id":         df["feature_id"].iloc[0] if len(df) else "",
            "product_suite":      df["product_suite"].mode().iloc[0] if len(df) else "",
            "gen_ai_module":      df["gen_ai_module"].mode().iloc[0] if len(df) else "",
            "total_requests":     int(len(df)),
            "total_tokens":       int(df["total_tokens"].sum()),
            "total_input_cost":   round(float(df["input_cost"].sum()), 4),
            "total_output_cost":  round(float(df["output_cost"].sum()), 4),
            "total_cost":         round(float(df["total_cost"].sum()), 4),
            "avg_latency_ms":     round(float(df["end_to_end_latency_ms"].mean()), 1),
            "top_model":          df["model"].mode().iloc[0] if len(df) else "",
            "top_partner":        df.groupby("partner_name")["total_cost"].sum().idxmax() if len(df) else "",
            "success_rate":       round(100.0 * (df["status"] == "Completed").sum() / len(df), 2) if len(df) else 0,
        }

    def build_tokens_df(self, df: pd.DataFrame) -> pd.DataFrame:
        return pd.DataFrame([
            {"metric": "Total Input Tokens",       "value": int(df["total_input_tokens"].sum())},
            {"metric": "Total Output Tokens",      "value": int(df["total_output_tokens"].sum())},
            {"metric": "Total Tokens",             "value": int(df["total_tokens"].sum())},
            {"metric": "Avg Input Tokens",         "value": round(df["total_input_tokens"].mean(), 1)},
            {"metric": "Avg Output Tokens",        "value": round(df["total_output_tokens"].mean(), 1)},
            {"metric": "P95 Input Tokens",         "value": round(df["total_input_tokens"].quantile(0.95), 1)},
            {"metric": "P95 Output Tokens",        "value": round(df["total_output_tokens"].quantile(0.95), 1)},
            {"metric": "Cached Input Tokens",      "value": int(df["cached_text_input_tokens"].sum())},
            {"metric": "Uncached Input Tokens",    "value": int(df["uncached_text_input_tokens"].sum())},
            {"metric": "Cache Hit Rate %",         "value": round(
                100.0 * df["cached_text_input_tokens"].sum() / max(df["total_input_tokens"].sum(), 1), 2
            )},
            {"metric": "Image Input Tokens",       "value": int(df["image_input_tokens"].sum())},
            {"metric": "Audio Input Tokens",       "value": int(df["audio_input_tokens"].sum())},
            {"metric": "Video Input Tokens",       "value": int(df["video_input_tokens"].sum())},
            {"metric": "Reasoning Output Tokens",  "value": int(df["reasoning_output_tokens"].sum())},
        ])

    def build_token_type_df(self, df: pd.DataFrame) -> pd.DataFrame:
        return pd.DataFrame([
            {"token_type": "Text Input",       "tokens": int(df["text_input_tokens"].sum())},
            {"token_type": "Cached Input",     "tokens": int(df["cached_text_input_tokens"].sum())},
            {"token_type": "Image Input",      "tokens": int(df["image_input_tokens"].sum())},
            {"token_type": "Audio Input",      "tokens": int(df["audio_input_tokens"].sum())},
            {"token_type": "Video Input",      "tokens": int(df["video_input_tokens"].sum())},
            {"token_type": "Text Output",      "tokens": int(df["text_output_tokens"].sum())},
            {"token_type": "Reasoning Output", "tokens": int(df["reasoning_output_tokens"].sum())},
        ])

    def build_models_df(self, df: pd.DataFrame) -> pd.DataFrame:
        return (
            df.groupby(["provider", "model"])
            .agg(
                request_count    = ("log_id", "count"),
                total_tokens     = ("total_tokens", "sum"),
                total_cost       = ("total_cost", "sum"),
                avg_latency_ms   = ("end_to_end_latency_ms", "mean"),
                avg_input_tokens = ("total_input_tokens", "mean"),
            )
            .round({"total_cost": 4, "avg_latency_ms": 1, "avg_input_tokens": 1})
            .sort_values("total_cost", ascending=False)
            .reset_index()
        )

    def build_partners_df(self, df: pd.DataFrame) -> pd.DataFrame:
        return (
            df.groupby(["partner_id", "partner_name"])
            .agg(
                request_count       = ("log_id", "count"),
                total_tokens        = ("total_tokens", "sum"),
                total_input_tokens  = ("total_input_tokens", "sum"),
                total_output_tokens = ("total_output_tokens", "sum"),
                total_cost          = ("total_cost", "sum"),
                avg_latency_ms      = ("end_to_end_latency_ms", "mean"),
            )
            .round({"total_cost": 4, "avg_latency_ms": 1})
            .sort_values("total_cost", ascending=False)
            .reset_index()
        )

    def build_latency_df(self, df: pd.DataFrame):
        lat = df["end_to_end_latency_ms"]
        summary = pd.DataFrame([
            {"metric": "Average", "latency_ms": round(lat.mean(), 1)},
            {"metric": "Median",  "latency_ms": round(lat.median(), 1)},
            {"metric": "P95",     "latency_ms": round(lat.quantile(0.95), 1)},
            {"metric": "P99",     "latency_ms": round(lat.quantile(0.99), 1)},
            {"metric": "Maximum", "latency_ms": round(lat.max(), 1)},
        ])
        by_model = (
            df.groupby("model")
            .agg(
                avg_latency_ms = ("end_to_end_latency_ms", "mean"),
                p95_latency_ms = ("end_to_end_latency_ms", lambda x: x.quantile(0.95)),
                request_count  = ("log_id", "count"),
            )
            .round(1)
            .reset_index()
        )
        return summary, by_model

    def build_cost_df(self, df: pd.DataFrame):
        total_cost   = df["total_cost"].sum()
        total_tokens = df["total_tokens"].sum()
        req_count    = len(df)

        summary = pd.DataFrame([
            {"metric": "Total Input Cost",   "value": round(float(df["input_cost"].sum()), 4)},
            {"metric": "Total Output Cost",  "value": round(float(df["output_cost"].sum()), 4)},
            {"metric": "Total Cost",         "value": round(float(total_cost), 4)},
            {"metric": "Cost per Request",   "value": round(float(total_cost / req_count), 6) if req_count else 0},
            {"metric": "Cost per 1K Tokens", "value": round(float(total_cost / (total_tokens / 1000)), 6) if total_tokens else 0},
        ])
        by_model = (
            df.groupby("model")
            .agg(total_cost=("total_cost", "sum"), request_count=("log_id", "count"))
            .round({"total_cost": 4})
            .sort_values("total_cost", ascending=False)
            .reset_index()
        )
        by_partner = (
            df.groupby("partner_name")
            .agg(total_cost=("total_cost", "sum"), request_count=("log_id", "count"))
            .round({"total_cost": 4})
            .sort_values("total_cost", ascending=False)
            .head(10)
            .reset_index()
        )
        df2 = df.copy()
        df2["day"] = pd.to_datetime(df2["created_time"]).dt.date
        daily = (
            df2.groupby("day")
            .agg(
                request_count = ("log_id", "count"),
                total_cost    = ("total_cost", "sum"),
                total_tokens  = ("total_tokens", "sum"),
            )
            .round({"total_cost": 4})
            .reset_index()
        )
        return summary, by_model, by_partner, daily

    def build_config_df(self, df: pd.DataFrame) -> pd.DataFrame:
        return (
            df.groupby(["provider", "model"])
            .agg(
                avg_temperature   = ("temperature", "mean"),
                avg_top_p         = ("top_p", "mean"),
                avg_max_tokens    = ("max_tokens", "mean"),
                avg_actual_output = ("total_output_tokens", "mean"),
                request_count     = ("log_id", "count"),
            )
            .assign(avg_unused_budget=lambda x: x["avg_max_tokens"] - x["avg_actual_output"])
            .round(3)
            .sort_values("avg_unused_budget", ascending=False)
            .reset_index()
        )

    def build_partner_tokens_df(self, df: pd.DataFrame) -> pd.DataFrame:
        return (
            df.groupby("partner_name")
            .agg(
                total_input_tokens  = ("total_input_tokens", "sum"),
                total_output_tokens = ("total_output_tokens", "sum"),
            )
            .sort_values("total_input_tokens", ascending=False)
            .head(10)
            .reset_index()
        )

    def build_duplicates_df(self, df: pd.DataFrame) -> pd.DataFrame:
        # Find repeated prompts using REQUEST_HASH — only works when column is populated
        if "request_hash" not in df.columns or df["request_hash"].isna().all():
            return pd.DataFrame(columns=["request_hash", "feature_id", "partner_name",
                                         "duplicate_count", "wasted_tokens", "wasted_cost"])
        return (
            df[df["request_hash"].notna()]
            .groupby(["request_hash", "feature_id", "partner_name"])
            .agg(
                duplicate_count = ("log_id", "count"),
                wasted_tokens   = ("total_tokens", "sum"),
                wasted_cost     = ("total_cost", "sum"),
            )
            .query("duplicate_count > 1")
            .round({"wasted_cost": 4})
            .sort_values("wasted_tokens", ascending=False)
            .reset_index()
        )

    def build_finish_reason_df(self, df: pd.DataFrame) -> pd.DataFrame:
        # finish_reason = 'length' means output was cut off — max_tokens too low
        if "finish_reason" not in df.columns or df["finish_reason"].isna().all():
            return pd.DataFrame(columns=["finish_reason", "count", "pct"])
        total = len(df)
        return (
            df["finish_reason"]
            .value_counts()
            .reset_index()
            .rename(columns={"index": "finish_reason", "finish_reason": "count"})
            .assign(pct=lambda x: round(100.0 * x["count"] / total, 2))
        )

    def build_prompt_analysis_df(self, df: pd.DataFrame) -> pd.DataFrame:
        # Sample of longest prompts — useful for spotting bloated prompts
        if "prompt_text" not in df.columns or df["prompt_text"].isna().all():
            return pd.DataFrame(columns=["log_id", "partner_name", "model",
                                         "prompt_length_chars", "total_input_tokens", "total_cost"])
        d = df[df["prompt_text"].notna()].copy()
        d["prompt_length_chars"] = d["prompt_text"].str.len()
        return (
            d[["log_id", "partner_name", "model", "prompt_length_chars",
               "total_input_tokens", "total_cost"]]
            .sort_values("prompt_length_chars", ascending=False)
            .head(20)
            .reset_index(drop=True)
        )

    def build_error_df(self, df: pd.DataFrame) -> pd.DataFrame:
        total = len(df)
        by_status = (
            df.groupby("status")
            .agg(count=("log_id", "count"), wasted_cost=("total_cost", "sum"))
            .assign(pct=lambda x: round(100.0 * x["count"] / total, 2))
            .round({"wasted_cost": 4})
            .reset_index()
        )
        return by_status

    def build_summary_all_features(self, df: pd.DataFrame) -> pd.DataFrame:
        return (
            df.groupby("feature_id")
            .agg(
                request_count  = ("log_id", "count"),
                total_tokens   = ("total_tokens", "sum"),
                total_cost     = ("total_cost", "sum"),
                avg_latency_ms = ("end_to_end_latency_ms", "mean"),
                top_model      = ("model", lambda x: x.mode().iloc[0] if len(x) else ""),
                top_partner    = ("partner_name", lambda x: x.mode().iloc[0] if len(x) else ""),
            )
            .round({"total_cost": 4, "avg_latency_ms": 1})
            .sort_values("total_cost", ascending=False)
            .reset_index()
        )

    def build_claude_summary(self, df: pd.DataFrame, kpis: dict) -> dict:
        # Compact summary dict sent to Claude — no raw text fields to keep tokens low
        config_df = self.build_config_df(df)
        dup_df    = self.build_duplicates_df(df)
        err_df    = self.build_error_df(df)
        finish_df = self.build_finish_reason_df(df)

        summary = {
            "overall": {
                "total_requests":  kpis["total_requests"],
                "total_tokens":    kpis["total_tokens"],
                "total_cost":      kpis["total_cost"],
                "avg_latency_ms":  kpis["avg_latency_ms"],
                "success_rate":    kpis["success_rate"],
            },
            "top_features_by_tokens": self.build_tokens_df(df)[
                ["metric", "value"]
            ].to_dict(orient="records"),
            "model_usage": self.build_models_df(df)[
                ["provider", "model", "request_count", "total_tokens",
                 "total_cost", "avg_latency_ms", "avg_input_tokens"]
            ].to_dict(orient="records"),
            "top_partners": self.build_partners_df(df).head(5)[
                ["partner_name", "request_count", "total_tokens",
                 "total_cost", "avg_latency_ms"]
            ].to_dict(orient="records"),
            "config": config_df.to_dict(orient="records") if not config_df.empty else [],
            "finish_reasons": finish_df.to_dict(orient="records") if not finish_df.empty else [],
            "errors": err_df.to_dict(orient="records") if not err_df.empty else [],
            "duplicate_requests": {
                "total_duplicates": int(dup_df["duplicate_count"].sum()) if not dup_df.empty else 0,
                "wasted_tokens":    int(dup_df["wasted_tokens"].sum())   if not dup_df.empty else 0,
                "wasted_cost":      round(float(dup_df["wasted_cost"].sum()), 4) if not dup_df.empty else 0,
            },
        }
        return summary

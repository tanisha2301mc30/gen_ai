import os
from dataclasses import dataclass
from dotenv import load_dotenv

load_dotenv()

@dataclass
class Settings:
    SNOWFLAKE_ACCOUNT: str
    SNOWFLAKE_USER: str
    SNOWFLAKE_PASSWORD: str
    SNOWFLAKE_WAREHOUSE: str
    SNOWFLAKE_ROLE: str
    DB: str
    SCHEMA: str
    ANTHROPIC_API_KEY: str
    CLAUDE_MODEL: str
    RED_API_URL: str
    RED_API_KEY: str
    RED_TEAMS_CHANNEL: str

def _load() -> Settings:
    def req(k):
        v = os.getenv(k, "").strip()
        if not v: raise EnvironmentError(f"Missing env var: {k}")
        return v
    def opt(k, d=""): return os.getenv(k, d).strip()

    return Settings(
        SNOWFLAKE_ACCOUNT   = req("SNOWFLAKE_ACCOUNT"),
        SNOWFLAKE_USER      = req("SNOWFLAKE_USER"),
        SNOWFLAKE_PASSWORD  = req("SNOWFLAKE_PASSWORD"),
        SNOWFLAKE_WAREHOUSE = req("SNOWFLAKE_WAREHOUSE"),
        SNOWFLAKE_ROLE      = opt("SNOWFLAKE_ROLE"),
        DB                  = opt("SNOWFLAKE_DATABASE", "GEN_AI_DB"),
        SCHEMA              = opt("SNOWFLAKE_SCHEMA", "LOGS_SCHEMA"),
        ANTHROPIC_API_KEY   = opt("ANTHROPIC_API_KEY"),
        CLAUDE_MODEL        = opt("CLAUDE_MODEL", "claude-sonnet-4-20250514"),
        RED_API_URL         = opt("RED_API_URL"),
        RED_API_KEY         = opt("RED_API_KEY"),
        RED_TEAMS_CHANNEL   = opt("RED_TEAMS_CHANNEL", "genai-analytics-reports"),
    )

settings = _load()

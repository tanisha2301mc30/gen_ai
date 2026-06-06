import logging
from contextlib import contextmanager
import pandas as pd
import snowflake.connector
from snowflake.connector import DictCursor
from config.settings import settings

logger = logging.getLogger(__name__)

class SnowflakeClient:

    @contextmanager
    def get_connection(self):
        conn = None
        try:
            params = {
                "account":        settings.SNOWFLAKE_ACCOUNT,
                "user":           settings.SNOWFLAKE_USER,
                "password":       settings.SNOWFLAKE_PASSWORD,
                "warehouse":      settings.SNOWFLAKE_WAREHOUSE,
                "database":       settings.DB,
                "schema":         settings.SCHEMA,
                "login_timeout":  30,
                "network_timeout": 120,
            }
            if settings.SNOWFLAKE_ROLE:
                params["role"] = settings.SNOWFLAKE_ROLE
            conn = snowflake.connector.connect(**params)
            logger.info(f"Connected → {settings.DB}.{settings.SCHEMA}")
            yield conn
        except snowflake.connector.errors.DatabaseError as e:
            logger.error(f"Snowflake error: {e}")
            raise
        finally:
            if conn and not conn.is_closed():
                conn.close()

    def test_connection(self) -> bool:
        try:
            with self.get_connection() as conn:
                cur = conn.cursor()
                cur.execute("SELECT CURRENT_VERSION(), CURRENT_USER(), CURRENT_ROLE(), CURRENT_WAREHOUSE()")
                r = cur.fetchone()
                print(f"\n── Connected ─────────────────────────────────────")
                print(f"  Version   : {r[0]}")
                print(f"  User      : {r[1]}  |  Role: {r[2]}")
                print(f"  Warehouse : {r[3]}")
                print(f"  DB.Schema : {settings.DB}.{settings.SCHEMA}")
                print(f"──────────────────────────────────────────────────\n")
            return True
        except Exception as e:
            print(f"\n── Connection FAILED: {e}")
            print("  Check: VPN, SNOWFLAKE_ACCOUNT format, credentials\n")
            return False

    def query(self, sql: str) -> pd.DataFrame:
        with self.get_connection() as conn:
            return self._run(conn, sql)

    def _run(self, conn, sql: str) -> pd.DataFrame:
        logger.info(f"Running: {sql[:120].strip()}...")
        cur = conn.cursor(DictCursor)
        cur.execute(sql)
        rows = cur.fetchall()
        df = pd.DataFrame(rows)
        if df.empty and cur.description:
            df = pd.DataFrame(columns=[d[0] for d in cur.description])
        df.columns = df.columns.str.lower()
        logger.info(f"  → {len(df):,} rows")
        return df

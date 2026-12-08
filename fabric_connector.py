import os
import sys
import csv
import json
import time
import struct
import tempfile
import datetime
from decimal import Decimal

try:
    import pyodbc
except ImportError:
    pyodbc = None

try:
    import msal
except ImportError:
    msal = None


CONFIG_FILE = os.path.join(os.path.abspath("."), "fabric_config.json")
TOKEN_CACHE_FILE = os.path.join(os.path.abspath("."), "fabric_token_cache.bin")

# Official Microsoft first-party public client ID (same as Azure CLI / azure-identity InteractiveBrowserCredential)
FABRIC_PUBLIC_CLIENT_ID = "04b07795-8ddb-461a-bbee-02f9e1bf7b46"
FABRIC_AUTHORITY = "https://login.microsoftonline.com/organizations"
FABRIC_SQL_SCOPES = ["https://database.windows.net/.default"]
SQL_COPT_SS_ACCESS_TOKEN = 1256

DEFAULT_WORKSPACE = "OneView-Prod"
DEFAULT_DATABASE = "wh_oneview"
DEFAULT_AUTH_MODE = "ActiveDirectoryInteractive"

SUPPORTED_AUTH_MODES = [
    ("ActiveDirectoryInteractive", "Microsoft Entra ID — Interactive SSO (Browser Login)"),
    ("ActiveDirectoryIntegrated", "Microsoft Entra ID — Integrated Windows SSO"),
    ("ActiveDirectoryServicePrincipal", "Microsoft Entra ID — Service Principal (Client ID + Secret)"),
    ("SqlPassword", "SQL Authentication (Username + Password)"),
]

DEFAULT_COMPANIES = [
    {"company_key": 1, "company_code": "01", "label": "LE01 (CompanyKey 1 / Code 01)"},
    {"company_key": 2, "company_code": "02", "label": "LE02 (CompanyKey 2 / Code 02)"},
    {"company_key": 3, "company_code": "03", "label": "LE03 (CompanyKey 3 / Code 03)"},
    {"company_key": 4, "company_code": "04", "label": "LE04 (CompanyKey 4 / Code 04)"},
    {"company_key": 5, "company_code": "05", "label": "LE05 (CompanyKey 5 / Code 05)"},
    {"company_key": 6, "company_code": "06", "label": "LE06 (CompanyKey 6 / Code 06)"},
    {"company_key": 7, "company_code": "07", "label": "LE07 (CompanyKey 7 / Code 07)"},
    {"company_key": 8, "company_code": "08", "label": "LE08 (CompanyKey 8 / Code 08)"},
]

# Exact T-SQL query located in Microsoft Fabric > OneView-Prod > wh_oneview
FABRIC_GL_QUERY_SQL = """
SET NOCOUNT ON;

DECLARE @CompanyKey INT = ?;
DECLARE @CompanyCode VARCHAR(2) = ?;
DECLARE @FromFiscalYearPeriod INT = ?;
DECLARE @ToFiscalYearPeriod INT = ?;

WITH GLActivity AS
(
    SELECT
        CONCAT(
            cm.CompanyCode,
            '-',
            CASE
                WHEN CHARINDEX(
                    '-',
                    ga.JournalSequenceNumber,
                    CHARINDEX('-', ga.JournalSequenceNumber) + 1
                ) > 0
                THEN LEFT(
                    ga.JournalSequenceNumber,
                    CHARINDEX(
                        '-',
                        ga.JournalSequenceNumber,
                        CHARINDEX('-', ga.JournalSequenceNumber) + 1
                    ) - 1
                )
                ELSE ga.JournalSequenceNumber
            END
        ) AS JournalKey,

        cm.CompanyCode,

        TRY_CONVERT(DATE, fc.DayDate, 105) AS AccountingDate,

        'USD' AS CurrencyCode,

        CASE
            WHEN CHARINDEX(
                '-',
                ga.JournalSequenceNumber,
                CHARINDEX('-', ga.JournalSequenceNumber) + 1
            ) > 0
            THEN LEFT(
                ga.JournalSequenceNumber,
                CHARINDEX(
                    '-',
                    ga.JournalSequenceNumber,
                    CHARINDEX('-', ga.JournalSequenceNumber) + 1
                ) - 1
            )
            ELSE ga.JournalSequenceNumber
        END AS JournalEntryMemo,

        tru.TruSourceAccountNumber,

        ga.DebitAmount,
        ga.CreditAmount,

        ga.JournalDescription AS LineMemo,

        cc.CostCenterCode,

        TRY_CAST(
            PARSENAME(
                REPLACE(ga.JournalSequenceNumber, '-', '.'),
                1
            ) AS BIGINT
        ) AS SourceLineOrder,

        CAST(
            ga.JournalSequenceNumber AS VARCHAR(250)
        ) AS SourceLineID,

        'GLActivity' AS RecordSource

    FROM [gold].[FactGLActivity] AS ga

    INNER JOIN [gold].[DimChartofAccountsTruSource] AS tru
        ON tru.TruSourceAccountKey = ga.TruSourceAccountKey

    INNER JOIN [gold].[DimCostCenter] AS cc
        ON cc.CostCenterKey = ga.CostCenterKey

    INNER JOIN [gold].[DimFiscalCalendar] AS fc
        ON fc.DateKey = ga.PostingDateKey

    INNER JOIN [gold].[DimCompany] AS cm
        ON cm.CompanyKey = ga.CompanyKey

    WHERE ga.CompanyKey = @CompanyKey
      AND cm.CompanyCode = @CompanyCode
      AND fc.FiscalYearPeriod BETWEEN
          @FromFiscalYearPeriod AND @ToFiscalYearPeriod
),

GLAdjustments AS
(
    SELECT
        CONCAT(
            adj.CompanyCode,
            '-',
            adj.JournalEntryNumber
        ) AS JournalKey,

        adj.CompanyCode,

        adj.AccountingDate,

        adj.CurrencyCode,

        adj.JournalDescription AS JournalEntryMemo,

        adj.TruSourceAccountNumber,

        adj.DebitAmount,
        adj.CreditAmount,

        adj.JournalDescription AS LineMemo,

        adj.CostCenterCode,

        adj.AdjustmentLineId AS SourceLineOrder,

        CAST(
            adj.AdjustmentLineId AS VARCHAR(250)
        ) AS SourceLineID,

        'GLAdjustments' AS RecordSource

    FROM [gold].[FactWDAdaptiveGLAdjustments] AS adj

    INNER JOIN [gold].[DimFiscalCalendar] AS fc
        ON TRY_CONVERT(DATE, fc.DayDate, 105)
           = adj.AccountingDate

    WHERE adj.CompanyCode = @CompanyCode
      AND fc.FiscalYearPeriod BETWEEN
          @FromFiscalYearPeriod AND @ToFiscalYearPeriod
),

CombinedGL AS
(
    SELECT
        JournalKey,
        CompanyCode,
        AccountingDate,
        CurrencyCode,
        JournalEntryMemo,
        TruSourceAccountNumber,
        DebitAmount,
        CreditAmount,
        LineMemo,
        CostCenterCode,
        SourceLineOrder,
        SourceLineID,
        RecordSource
    FROM GLActivity

    UNION ALL

    SELECT
        JournalKey,
        CompanyCode,
        AccountingDate,
        CurrencyCode,
        JournalEntryMemo,
        TruSourceAccountNumber,
        DebitAmount,
        CreditAmount,
        LineMemo,
        CostCenterCode,
        SourceLineOrder,
        SourceLineID,
        RecordSource
    FROM GLAdjustments
),

NumberedGL AS
(
    SELECT
        *,

        DENSE_RANK() OVER
        (
            ORDER BY JournalKey
        ) AS HeaderKey,

        ROW_NUMBER() OVER
        (
            PARTITION BY JournalKey
            ORDER BY
                SourceLineOrder,
                SourceLineID
        ) AS RowID

    FROM CombinedGL
)

SELECT
    gl.JournalKey AS [JournalKey],

    gl.JournalKey AS [AccountingJournalID],

    '' AS [AccountingJournalReferenceID],

    'Y' AS [Submit],

    'N' AS [AddOnlyJournal],

    '' AS [JournalNumber],

    gl.HeaderKey AS [HeaderKey],

    'Organization_Reference_ID'
        AS [CompanyReferenceIDType],

    CONCAT('LE', gl.CompanyCode)
        AS [CompanyReferenceID],

    gl.CurrencyCode AS [Currency],

    'ACTUALS' AS [LedgerType],

    '' AS [BookCode],

    CONVERT(
        VARCHAR(10),
        gl.AccountingDate,
        23
    ) AS [AccountingDate],

    'Conversion' AS [JournalSource],

    0 AS [Record_Quantity],

    gl.JournalEntryMemo AS [JournalEntryMemo],

    '' AS [OptionalBalancingWorktags_Business_Unit_ID],

    '' AS [JournalExternalReferenceID],

    gl.RowID AS [ROW_ID],

    CASE
        WHEN gl.RecordSource = 'GLActivity'
        THEN gl.SourceLineOrder
        ELSE gl.RowID
    END AS [LineOrder],

    '' AS [LineCompanyReferenceIDType],

    CONCAT('LE', gl.CompanyCode)
        AS [LineCompanyReferenceID],

    'Account_Set_ID'
        AS [LedgerAccountReferenceID_ParentIDType],

    'TruSource'
        AS [LedgerAccountReferenceID_ParentID],

    'Ledger_Account_ID'
        AS [LedgerAccountReferenceIDType],

    gl.TruSourceAccountNumber
        AS [LedgerAccountReference],

    CASE
        WHEN CHARINDEX('_', gl.TruSourceAccountNumber) > 0
        THEN LEFT(
            gl.TruSourceAccountNumber,
            CHARINDEX('_', gl.TruSourceAccountNumber) - 1
        )
        ELSE gl.TruSourceAccountNumber
    END AS [LedgerAccountReferenceID],

    CASE
        WHEN gl.TruSourceAccountNumber
             LIKE '%[_][0-9][0-9][_][0-9][0-9]'
        THEN CONCAT(
            'LE',
            RIGHT(gl.TruSourceAccountNumber, 2)
        )
        ELSE ''
    END AS [IntercompanyAffiliate],

    gl.DebitAmount AS [DebitAmount],

    gl.CreditAmount AS [CreditAmount],

    gl.CurrencyCode AS [LineCurrency],

    gl.LineMemo AS [LineMemo],

    '' AS [JournalLineExternalReferenceID],

    '' AS [BudgetDate],

    gl.CostCenterCode
        AS [Worktag_Cost_Center_Reference_ID],

    '' AS [Worktag_Spend_Category_ID],

    '' AS [Worktag_Business_Unit_ID],

    '' AS [Worktag_Region_Reference_ID],

    '' AS [Worktag_Custom_Organization_Reference_ID],

    '' AS [Worktag_Custom_Worktag_4_ID],

    '' AS [Worktag_Custom_Worktag_5_ID],

    '' AS [Worktag_Custom_Worktag_1_ID],

    '' AS [Worktag_Revenue_Category_ID],

    '' AS [Worktag_Bank_Account_ID],

    '' AS [Worktag_Loan_ID],

    '' AS [Worktag_Custom_Worktag_2_ID]

FROM NumberedGL AS gl

ORDER BY
    [AccountingJournalID],
    [ROW_ID];
"""


def _serialize_cell(val):
    """Converts SQL driver values (Decimal, date, datetime, None) to clean CSV strings."""
    if val is None:
        return ""
    if isinstance(val, Decimal):
        return format(val, "f")
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    return str(val)


def detect_odbc_driver():
    """Finds the best installed Microsoft SQL Server ODBC driver on Windows."""
    if pyodbc is None:
        return None, []
    try:
        installed = list(pyodbc.drivers())
    except Exception:
        installed = []
    preferred = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server",
    ]
    for drv in preferred:
        if drv in installed:
            return drv, installed
    return (installed[0] if installed else None), installed


class FabricConnector:
    """Manages local config & parameterized T-SQL queries against Microsoft Fabric Warehouse."""

    def __init__(self):
        self._config = self._load_config()
        self._token_cache = self._load_token_cache()

    def _load_token_cache(self):
        if msal is None:
            return None
        cache = msal.SerializableTokenCache()
        if os.path.exists(TOKEN_CACHE_FILE):
            try:
                with open(TOKEN_CACHE_FILE, "r", encoding="utf-8") as f:
                    cache.deserialize(f.read())
            except Exception:
                pass
        return cache

    def _save_token_cache(self):
        if self._token_cache is not None and self._token_cache.has_state_changed:
            try:
                with open(TOKEN_CACHE_FILE, "w", encoding="utf-8") as f:
                    f.write(self._token_cache.serialize())
            except Exception:
                pass

    def _clear_token_cache(self):
        if msal is not None:
            self._token_cache = msal.SerializableTokenCache()
        if os.path.exists(TOKEN_CACHE_FILE):
            try:
                os.remove(TOKEN_CACHE_FILE)
            except Exception:
                pass

    def _load_config(self):
        cfg = {
            "workspace": os.environ.get("FABRIC_WORKSPACE", DEFAULT_WORKSPACE),
            "database": os.environ.get("FABRIC_DATABASE", DEFAULT_DATABASE),
            "server": os.environ.get("FABRIC_SQL_ENDPOINT", "").strip(),
            "auth_mode": os.environ.get("FABRIC_AUTH_MODE", DEFAULT_AUTH_MODE),
            "username": os.environ.get("FABRIC_USERNAME", "").strip(),
            "secret": os.environ.get("FABRIC_SECRET", "").strip(),
        }
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                for k in ("workspace", "database", "server", "auth_mode", "username", "secret"):
                    if saved.get(k) is not None and str(saved.get(k)).strip() != "":
                        cfg[k] = str(saved[k]).strip()
            except Exception:
                pass
        return cfg

    def save_config(self, server=None, database=None, workspace=None, auth_mode=None, username=None, secret=None):
        """Persists Microsoft Fabric connection settings locally in fabric_config.json (gitignored)."""
        if server is not None:
            clean_srv = str(server).strip()
            # Strip accidental tcp: prefix or trailing comma/port whitespace
            if clean_srv.lower().startswith("tcp:"):
                clean_srv = clean_srv[4:].strip()
            self._config["server"] = clean_srv
        if database is not None and str(database).strip():
            self._config["database"] = str(database).strip()
        if workspace is not None and str(workspace).strip():
            self._config["workspace"] = str(workspace).strip()
        if auth_mode is not None and str(auth_mode).strip():
            self._config["auth_mode"] = str(auth_mode).strip()
        if username is not None:
            new_user = str(username).strip()
            if new_user != self._config.get("username", ""):
                self._clear_token_cache()
            self._config["username"] = new_user
        if secret is not None:
            # Keep existing secret if caller passes empty placeholder when unchanged
            if str(secret).strip() != "__UNCHANGED__":
                self._config["secret"] = str(secret).strip()

        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(self._config, f, indent=2)
            return True
        except Exception as e:
            print(f"[FabricConnector] Failed to save config: {e}")
            return False

    def get_status(self):
        driver, installed = detect_odbc_driver()
        srv = self._config.get("server", "")
        has_secret = bool(self._config.get("secret"))
        return {
            "pyodbc_installed": pyodbc is not None,
            "odbc_driver": driver,
            "installed_drivers": installed,
            "configured": bool(srv),
            "workspace": self._config.get("workspace", DEFAULT_WORKSPACE),
            "database": self._config.get("database", DEFAULT_DATABASE),
            "server": srv,
            "auth_mode": self._config.get("auth_mode", DEFAULT_AUTH_MODE),
            "username": self._config.get("username", ""),
            "has_secret": has_secret,
            "default_companies": DEFAULT_COMPANIES,
            "auth_modes": [{"id": m[0], "label": m[1]} for m in SUPPORTED_AUTH_MODES],
            "config_file": CONFIG_FILE,
        }

    def _acquire_interactive_token(self, force_refresh=False):
        """Acquires an Entra ID access token for Fabric SQL via system browser SSO (avoids ODBC FA004 0x534)."""
        if msal is None:
            return None
        if force_refresh:
            self._clear_token_cache()
        if self._token_cache is None:
            self._token_cache = self._load_token_cache()

        app = msal.PublicClientApplication(
            client_id=FABRIC_PUBLIC_CLIENT_ID,
            authority=FABRIC_AUTHORITY,
            token_cache=self._token_cache,
        )

        login_hint = (self._config.get("username") or "").strip() or None
        result = None

        if not force_refresh:
            accounts = app.get_accounts(username=login_hint) if login_hint else app.get_accounts()
            if accounts:
                result = app.acquire_token_silent(FABRIC_SQL_SCOPES, account=accounts[0])

        if not result or "access_token" not in result:
            result = app.acquire_token_interactive(
                scopes=FABRIC_SQL_SCOPES,
                login_hint=login_hint,
                timeout=120,
            )

        self._save_token_cache()

        if not result or "access_token" not in result:
            err = (result or {}).get("error_description") or (result or {}).get("error") or "Interactive Microsoft sign-in was cancelled or failed."
            raise RuntimeError(f"Microsoft Entra ID sign-in failed: {err}")

        return result["access_token"]

    def _build_token_struct(self, access_token):
        token_bytes = access_token.encode("utf-16-le")
        return struct.pack(f"<I{len(token_bytes)}s", len(token_bytes), token_bytes)

    def _build_base_connection_string(self, timeout=30):
        if pyodbc is None:
            raise RuntimeError("Python package 'pyodbc' is not installed. Run: pip install pyodbc")
        driver, _ = detect_odbc_driver()
        if not driver:
            raise RuntimeError(
                "Microsoft ODBC Driver 18 (or 17) for SQL Server was not found on this PC. "
                "Please install 'ODBC Driver 18 for SQL Server'."
            )
        server = (self._config.get("server") or "").strip()
        if not server:
            raise ValueError(
                "Fabric SQL Analytics Endpoint is not configured. Open Microsoft Fabric > "
                "OneView-Prod > wh_oneview > Settings > SQL connection string and paste it in Fabric Settings."
            )
        database = (self._config.get("database") or DEFAULT_DATABASE).strip()
        return ";".join([
            f"DRIVER={{{driver}}}",
            f"SERVER={server}",
            f"DATABASE={database}",
            "Encrypt=yes",
            "TrustServerCertificate=no",
            f"Connection Timeout={timeout}",
        ])

    def _build_connection_string(self):
        base_str = self._build_base_connection_string(timeout=30)
        auth_mode = (self._config.get("auth_mode") or DEFAULT_AUTH_MODE).strip()
        username = (self._config.get("username") or "").strip()
        secret = (self._config.get("secret") or "").strip()

        parts = [base_str]
        if auth_mode == "ActiveDirectoryInteractive":
            parts.append("Authentication=ActiveDirectoryInteractive")
            if username:
                parts.append(f"UID={username}")
        elif auth_mode == "ActiveDirectoryIntegrated":
            parts.append("Authentication=ActiveDirectoryIntegrated")
        elif auth_mode == "ActiveDirectoryServicePrincipal":
            if not username or not secret:
                raise ValueError("Service Principal authentication requires both Client ID (Username) and Client Secret.")
            parts.append("Authentication=ActiveDirectoryServicePrincipal")
            parts.append(f"UID={username}")
            parts.append(f"PWD={secret}")
        elif auth_mode == "SqlPassword":
            if not username or not secret:
                raise ValueError("SQL Authentication requires both Username and Password.")
            parts.append(f"UID={username}")
            parts.append(f"PWD={secret}")
        else:
            parts.append(f"Authentication={auth_mode}")
            if username:
                parts.append(f"UID={username}")

        return ";".join(parts)

    def _connect(self, timeout=30):
        auth_mode = (self._config.get("auth_mode") or DEFAULT_AUTH_MODE).strip()
        # Use MSAL system-browser OAuth2 token + SQL_COPT_SS_ACCESS_TOKEN for Entra Interactive SSO
        # This avoids ODBC Driver 18 FA004 (0x534 state 11) failures in desktop/WebView worker threads.
        if auth_mode == "ActiveDirectoryInteractive" and msal is not None:
            base_conn_str = self._build_base_connection_string(timeout=timeout)
            access_token = self._acquire_interactive_token(force_refresh=False)
            token_struct = self._build_token_struct(access_token)
            try:
                return pyodbc.connect(
                    base_conn_str,
                    attrs_before={SQL_COPT_SS_ACCESS_TOKEN: token_struct},
                    timeout=timeout,
                )
            except Exception as first_err:
                # If cached token was rejected/expired, retry once with fresh interactive browser sign-in
                err_txt = str(first_err).lower()
                if any(k in err_txt for k in ("token", "expired", "login failed", "fa004", "18456")):
                    access_token = self._acquire_interactive_token(force_refresh=True)
                    token_struct = self._build_token_struct(access_token)
                    return pyodbc.connect(
                        base_conn_str,
                        attrs_before={SQL_COPT_SS_ACCESS_TOKEN: token_struct},
                        timeout=timeout,
                    )
                raise

        conn_str = self._build_connection_string()
        return pyodbc.connect(conn_str, timeout=timeout)

    def test_connection(self):
        """Tests live connectivity to Microsoft Fabric warehouse (wh_oneview)."""
        start_t = time.time()
        try:
            with self._connect(timeout=30) as conn:
                cur = conn.cursor()
                cur.execute("SELECT DB_NAME() AS CurrentDB, SYSTEM_USER AS LoginUser")
                row = cur.fetchone()
                db_name = row[0] if row else self._config.get("database")
                login_user = row[1] if row and len(row) > 1 else ""
                elapsed = round(time.time() - start_t, 2)
                return {
                    "success": True,
                    "database": str(db_name),
                    "user": str(login_user),
                    "elapsed_seconds": elapsed,
                    "message": f"Connected to {db_name} ({elapsed}s)",
                }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def fetch_companies(self):
        """Fetches live CompanyKey & CompanyCode list from [gold].[DimCompany] in Fabric."""
        try:
            with self._connect(timeout=30) as conn:
                cur = conn.cursor()
                cur.execute(
                    "SELECT DISTINCT CompanyKey, CompanyCode FROM [gold].[DimCompany] "
                    "WHERE CompanyCode IS NOT NULL ORDER BY CompanyKey"
                )
                companies = []
                for row in cur.fetchall():
                    ckey = int(row[0])
                    ccode = str(row[1]).strip().zfill(2)
                    companies.append({
                        "company_key": ckey,
                        "company_code": ccode,
                        "label": f"LE{ccode} (CompanyKey {ckey} / Code {ccode})",
                    })
                if not companies:
                    return {"success": True, "companies": DEFAULT_COMPANIES, "live": False}
                return {"success": True, "companies": companies, "live": True}
        except Exception as e:
            return {"success": False, "error": str(e), "companies": DEFAULT_COMPANIES}

    def execute_journal_query(self, company_key, company_code, from_year, from_period, to_year=None, to_period=None):
        """Executes the parameterized OneView-Prod wh_oneview GL query and stages the result as a CSV."""
        try:
            c_key = int(company_key)
        except (TypeError, ValueError):
            raise ValueError(f"Invalid CompanyKey: {company_key}")

        c_code = str(company_code).strip()
        if c_code.upper().startswith("LE"):
            c_code = c_code[2:]
        if not c_code.isdigit():
            raise ValueError(f"Invalid CompanyCode: {company_code}")
        c_code = c_code.zfill(2)[:2]

        fy_from = int(from_year)
        fp_from = int(from_period)
        fy_to = int(to_year) if to_year not in (None, "") else fy_from
        fp_to = int(to_period) if to_period not in (None, "") else fp_from

        if not (1 <= fp_from <= 12) or not (1 <= fp_to <= 12):
            raise ValueError("Fiscal period must be between 01 and 12.")

        from_fyp = fy_from * 100 + fp_from
        to_fyp = fy_to * 100 + fp_to
        if from_fyp > to_fyp:
            raise ValueError(f"From Period ({from_fyp}) cannot be later than To Period ({to_fyp}).")

        start_t = time.time()
        with self._connect(timeout=60) as conn:
            cur = conn.cursor()
            cur.execute(FABRIC_GL_QUERY_SQL, (c_key, c_code, from_fyp, to_fyp))

            while cur.description is None and cur.nextset():
                pass

            if cur.description is None:
                raise RuntimeError("Query executed successfully but returned no result set.")

            columns = [col[0] for col in cur.description]
            rows = cur.fetchall()

        elapsed = round(time.time() - start_t, 2)

        if not rows:
            return {
                "success": False,
                "error": (
                    f"No accounting journal records found in {self._config.get('database', DEFAULT_DATABASE)} "
                    f"for LE{c_code} (CompanyKey={c_key}) in FiscalYearPeriod {from_fyp}–{to_fyp}."
                ),
                "total_rows": 0,
                "elapsed_seconds": elapsed,
            }

        # Stage queried rows into a clean local CSV file so the exact ETL/Claude pipeline can ingest it
        stage_dir = os.path.join(tempfile.gettempdir(), "WorkdayEIBStudio_Fabric")
        os.makedirs(stage_dir, exist_ok=True)

        if from_fyp == to_fyp:
            period_tag = f"{fy_from}P{fp_from:02d}"
        else:
            period_tag = f"{fy_from}P{fp_from:02d}_to_{fy_to}P{fp_to:02d}"

        filename = f"Fabric_Accounting_Journal_LE{c_code}_{period_tag}.csv"
        staged_path = os.path.join(stage_dir, filename)

        header_key_idx = columns.index("HeaderKey") if "HeaderKey" in columns else (
            columns.index("JournalKey") if "JournalKey" in columns else 0
        )
        unique_journals = set()

        with open(staged_path, "w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(columns)
            for row in rows:
                serialized = [_serialize_cell(v) for v in row]
                writer.writerow(serialized)
                if header_key_idx < len(serialized) and serialized[header_key_idx]:
                    unique_journals.add(serialized[header_key_idx])

        suggested_output = f"Import_Accounting_Journal_LE{c_code}_{period_tag}"

        return {
            "success": True,
            "filepath": staged_path,
            "filename": filename,
            "size": os.path.getsize(staged_path),
            "format": "FABRIC-SQL",
            "total_rows": len(rows),
            "total_journals": max(len(unique_journals), 1),
            "columns": columns,
            "elapsed_seconds": elapsed,
            "suggested_output_name": suggested_output,
            "query_params": {
                "workspace": self._config.get("workspace", DEFAULT_WORKSPACE),
                "database": self._config.get("database", DEFAULT_DATABASE),
                "company_key": c_key,
                "company_code": c_code,
                "from_fiscal_year_period": from_fyp,
                "to_fiscal_year_period": to_fyp,
            },
        }


_fabric_instance = None


def get_fabric_connector():
    global _fabric_instance
    if _fabric_instance is None:
        _fabric_instance = FabricConnector()
    return _fabric_instance

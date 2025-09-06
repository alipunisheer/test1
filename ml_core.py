# ml_core.py
import os
import sqlite3
from typing import Optional, Dict

import pandas as pd
import jdatetime

from sklearn.preprocessing import OneHotEncoder
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline
from sklearn.linear_model import LinearRegression
from sklearn.ensemble import RandomForestRegressor
from xgboost import XGBRegressor
from lightgbm import LGBMRegressor
from sklearn.model_selection import train_test_split
from sklearn.metrics import r2_score, mean_absolute_error, mean_squared_error

# ---------- تنظیمات فایل‌ها ----------
DB_FILE = "sales.db"
EXCEL_FILE = "Book1.xlsx"          # ورودی فروش
PROMO_EXCEL_FILE = "Promo.xlsx"    # ورودی پروموشن (اختیاری)
TABLE_NAME = "sales_data"

REPORT_PATH = "ingest_report.xlsx"
PREDICT_XLSX_PATH = "sales_prediction.xlsx"

# ---------- نام ماه/فصل فارسی ----------
months = ['فروردین','اردیبهشت','خرداد','تیر','مرداد','شهریور','مهر','آبان','آذر','دی','بهمن','اسفند']
seasons = ['بهار','تابستان','پاییز','زمستان']

def get_month_name(sh_date: str) -> str:
    try:
        m = int(str(sh_date).split('/')[1])
        return months[m-1]
    except Exception:
        return "نامشخص"

def get_season(sh_date: str) -> str:
    try:
        m = int(str(sh_date).split('/')[1])
        return seasons[(m-1)//3]
    except Exception:
        return "نامشخص"

def shamsi_to_weekday(sh_date: str) -> str:
    try:
        y, m, d = map(int, str(sh_date).split('/'))
        return jdatetime.date(y, m, d).togregorian().strftime('%A')
    except Exception:
        return "نامشخص"

def convert_shamsi_to_gregorian(date_str: str):
    try:
        y, m, d = map(int, str(date_str).replace('-', '/').split('/'))
        return jdatetime.date(y, m, d).togregorian()
    except Exception:
        return pd.NaT

def _safe_month_num(d):
    try:
        return str(int(str(d).split('/')[1]))
    except Exception:
        return "0"

# ---------- اتصال دیتابیس ----------
def connect_db():
    conn = sqlite3.connect(DB_FILE)
    conn.execute("PRAGMA journal_mode=WAL;")
    return conn

def _ensure_columns(conn: sqlite3.Connection) -> None:
    """
    اگر ستون‌های جدید وجود نداشتند، به جدول اضافه می‌کند:
    - grossdiscount (REAL DEFAULT 0)
    - promotionstate (INTEGER DEFAULT 0)
    """
    cur = conn.cursor()
    cur.execute(f"PRAGMA table_info({TABLE_NAME})")
    cols = {row[1] for row in cur.fetchall()}
    if "grossdiscount" not in cols:
        cur.execute(f"ALTER TABLE {TABLE_NAME} ADD COLUMN grossdiscount REAL DEFAULT 0")
    if "promotionstate" not in cols:
        cur.execute(f"ALTER TABLE {TABLE_NAME} ADD COLUMN promotionstate INTEGER DEFAULT 0")
    conn.commit()

def init_db():
    conn = connect_db()
    cur = conn.cursor()
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
            productcode    TEXT,
            accountname    TEXT,
            FullShamsiDate TEXT,
            GrossWeight    REAL,
            sales_center   TEXT,
            grossdiscount  REAL DEFAULT 0,
            promotionstate INTEGER DEFAULT 0
        )
    """)
    cur.execute(f"""
        CREATE UNIQUE INDEX IF NOT EXISTS idx_{TABLE_NAME}_unique
        ON {TABLE_NAME} (FullShamsiDate, productcode, accountname)
    """)
    conn.commit()
    _ensure_columns(conn)
    conn.close()

def reset_db(drop_file: bool = False):
    if drop_file and os.path.exists(DB_FILE):
        os.remove(DB_FILE)
    else:
        conn = connect_db()
        cur = conn.cursor()
        cur.execute(f"DROP TABLE IF EXISTS {TABLE_NAME}")
        cur.execute("DROP TABLE IF EXISTS ingest_meta")
        conn.commit()
        conn.close()
    init_db()

def load_data_from_db(filters: Optional[Dict[str, str]] = None) -> pd.DataFrame:
    conn = connect_db()
    try:
        base = f"""SELECT productcode, accountname, FullShamsiDate, GrossWeight,
                          sales_center, grossdiscount, promotionstate
                   FROM {TABLE_NAME}"""
        params = []
        if filters:
            where_parts = []
            for k, v in filters.items():
                where_parts.append(f"{k} = ?")
                params.append(v)
            query = base + " WHERE " + " AND ".join(where_parts)
        else:
            query = base
        df = pd.read_sql(query, conn, params=params)
    finally:
        conn.close()
    return df

# ---------- خواندن و درج از اکسل (Book1.xlsx) ----------
def _detect_discount_column(df: pd.DataFrame) -> str:
    """
    تشخیص نام ستون تخفیف در اکسل، حالت‌های رایج را پوشش می‌دهد.
    برمی‌گرداند 'grossdiscount' (پس از rename) یا '' اگر ستونی پیدا نشود.
    """
    # نقشه‌ی نام‌ها را به lower ببریم
    lower_map = {c: str(c).strip().lower() for c in df.columns}
    cand = None
    for c in df.columns:
        lc = lower_map[c]
        if lc in ("grossdiscount", "gross_discount", "gross discount", "discount", "promo", "promodiscount"):
            cand = c
            break
    if cand:
        if cand != "grossdiscount":
            df.rename(columns={cand: "grossdiscount"}, inplace=True)
        return "grossdiscount"
    return ""

def load_excel_to_db():
    """
    اکسل Book1.xlsx را می‌خواند و با INSERT OR IGNORE درج می‌کند.
    - ستون grossdiscount واقعی (اگر در اکسل هست) ذخیره می‌شود.
    - promotionstate هنگام درج 0 می‌ماند (بعداً با فایل پرومو ست می‌شود).
    - گزارش ingest_report.xlsx را می‌سازد.
    """
    if not os.path.exists(EXCEL_FILE):
        return None

    df = pd.read_excel(EXCEL_FILE, dtype={'productcode': str})

    # نرمال‌سازی نام ستون‌ها
    if "Gross Weight" in df.columns and "GrossWeight" not in df.columns:
        df.rename(columns={"Gross Weight": "GrossWeight"}, inplace=True)

    disc_col = _detect_discount_column(df)
    if not disc_col:
        df["grossdiscount"] = 0.0

    if 'sales_center' not in df.columns:
        df['sales_center'] = 'نامشخص'

    required = ['productcode', 'accountname', 'FullShamsiDate', 'GrossWeight', 'sales_center', 'grossdiscount']
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Required columns missing from Excel: {missing}")

    # تایپ‌ها
    df['productcode']    = df['productcode'].fillna('').astype(str).str.zfill(11)
    df['accountname']    = df['accountname'].astype(str).str.strip()
    df['FullShamsiDate'] = df['FullShamsiDate'].astype(str)
    df['GrossWeight']    = pd.to_numeric(df['GrossWeight'], errors='coerce').fillna(0.0)
    df['grossdiscount']  = pd.to_numeric(df['grossdiscount'], errors='coerce').fillna(0.0)
    df['promotionstate'] = 0  # بعداً با فایل Promo.xlsx آپدیت می‌شود

    df_ins = df[required + ['promotionstate']].copy()
    key_cols = ['FullShamsiDate', 'productcode', 'accountname']

    conn = connect_db()
    try:
        try:
            existing = pd.read_sql(f"SELECT {', '.join(key_cols)} FROM {TABLE_NAME}", conn)
        except Exception:
            existing = pd.DataFrame(columns=key_cols)

        excel_keys_df = df_ins[key_cols].copy()
        total_rows_excel   = len(df_ins)
        unique_rows_excel  = len(excel_keys_df.drop_duplicates())
        self_dups_in_excel = total_rows_excel - unique_rows_excel

        excel_unique_keys = set(map(tuple, excel_keys_df.drop_duplicates().values.tolist()))
        db_existing_keys  = set(map(tuple, existing.values.tolist())) if not existing.empty else set()
        dup_vs_db = sum(1 for k in excel_unique_keys if k in db_existing_keys)
        expected_to_insert = unique_rows_excel - dup_vs_db

        # INSERT OR IGNORE
        sql = f"""INSERT OR IGNORE INTO {TABLE_NAME}
                  (productcode, accountname, FullShamsiDate, GrossWeight, sales_center, grossdiscount, promotionstate)
                  VALUES (?, ?, ?, ?, ?, ?, ?)"""
        cur = conn.cursor()
        before = conn.total_changes

        def _none(x): return None if pd.isna(x) else x
        rows = [tuple(_none(v) for v in r) for r in df_ins.itertuples(index=False, name=None)]
        if rows:
            batch = 500
            for i in range(0, len(rows), batch):
                cur.executemany(sql, rows[i:i+batch])
            conn.commit()
        actually_inserted = conn.total_changes - before

        # گزارش
        df_self_dups = df_ins[df_ins.duplicated(subset=key_cols, keep='first')].copy()
        if dup_vs_db > 0:
            df_dup_vs_db = df_ins.merge(
                pd.DataFrame(list(db_existing_keys), columns=key_cols),
                on=key_cols, how='inner'
            )
            if len(df_dup_vs_db) > 100_000:
                df_dup_vs_db = df_dup_vs_db.head(100_000)
        else:
            df_dup_vs_db = pd.DataFrame(columns=df_ins.columns)

        summary_df = pd.DataFrame([{
            'total_rows_in_excel': total_rows_excel,
            'unique_key_rows_in_excel': unique_rows_excel,
            'self_duplicates_in_excel': self_dups_in_excel,
            'duplicates_vs_existing_db': dup_vs_db,
            'expected_to_insert': expected_to_insert,
            'actually_inserted': actually_inserted,
        }])

        with pd.ExcelWriter(REPORT_PATH, engine='xlsxwriter') as writer:
            summary_df.to_excel(writer, index=False, sheet_name='Summary')
            df_self_dups.to_excel(writer, index=False, sheet_name='Self_Duplicates')
            df_dup_vs_db.to_excel(writer, index=False, sheet_name='Duplicates_VS_DB')

        return {
            "stats": {
                "total_rows_excel": total_rows_excel,
                "unique_rows_excel": unique_rows_excel,
                "self_dups_in_excel": self_dups_in_excel,
                "dup_vs_db": dup_vs_db,
                "expected_to_insert": expected_to_insert,
                "actually_inserted": actually_inserted
            },
            "report_path": REPORT_PATH
        }
    finally:
        conn.close()

# ---------- اعمال پروموشن بر اساس Promo.xlsx ----------
def _norm_shamsi(s: str) -> str:
    """ورودی‌های تاریخ شمسی را به 'YYYY/MM/DD' نرمال می‌کند."""
    try:
        parts = str(s).replace('-', '/').split('/')
        y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
        return f"{y:04d}/{m:02d}/{d:02d}"
    except Exception:
        return ""

def _read_promotions_shamsi() -> pd.DataFrame:
    if not os.path.exists(PROMO_EXCEL_FILE):
        return pd.DataFrame(columns=["productcode","accountname","start_s","end_s"])
    dfp = pd.read_excel(PROMO_EXCEL_FILE)
    dfp.columns = [str(c).strip().lower() for c in dfp.columns]
    rename_map = {
        "product_code":"productcode",
        "account_name":"accountname",
        "gross_discount":"grossdiscount",  # وجودش اجباری نیست
        "start_promo":"startpromo",
        "end_promo":"endpromo",
    }
    dfp = dfp.rename(columns=rename_map)
    need = ["productcode","accountname","startpromo","endpromo"]
    for c in need:
        if c not in dfp.columns:
            return pd.DataFrame(columns=["productcode","accountname","start_s","end_s"])
    dfp["productcode"] = dfp["productcode"].astype(str).str.zfill(11)
    dfp["accountname"] = dfp["accountname"].astype(str).str.strip()
    dfp["start_s"] = dfp["startpromo"].apply(_norm_shamsi)
    dfp["end_s"]   = dfp["endpromo"].apply(_norm_shamsi)
    dfp = dfp[(dfp["start_s"]!="") & (dfp["end_s"]!="")]
    return dfp[["productcode","accountname","start_s","end_s"]]

def apply_promotion_state_from_excel() -> Dict[str, int]:
    """
    تمام رکوردهای جدول را promotionstate=0 می‌کند،
    سپس برای بازه‌های Promo.xlsx، رکوردهای منطبق را 1 می‌کند.
    (grossdiscount واقعی دست‌نخورده می‌ماند)
    """
    promos = _read_promotions_shamsi()
    conn = connect_db()
    cur = conn.cursor()
    try:
        # صفر کردن همه
        cur.execute(f"UPDATE {TABLE_NAME} SET promotionstate = 0")
        updated_sum = 0
        if not promos.empty:
            for r in promos.itertuples(index=False):
                cur.execute(
                    f"""UPDATE {TABLE_NAME}
                        SET promotionstate = 1
                        WHERE productcode=? AND accountname=?
                          AND FullShamsiDate BETWEEN ? AND ?""",
                    (r.productcode, r.accountname, r.start_s, r.end_s)
                )
                updated_sum += cur.rowcount if cur.rowcount is not None else 0
        conn.commit()
        return {"updated_rows": int(updated_sum), "promo_ranges": int(len(promos))}
    finally:
        conn.close()

# ---------- Feature Engineering + Train/Predict ----------
def _prepare_features(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["GregorianDate"]   = pd.to_datetime(df["FullShamsiDate"].apply(convert_shamsi_to_gregorian))
    # grossdiscount و promotionstate از DB می‌آیند (واقعی/پرچم)

    df["ShamsiMonthName"] = df["FullShamsiDate"].apply(get_month_name)
    df["Weekday"]         = df["FullShamsiDate"].apply(shamsi_to_weekday)
    df["Season"]          = df["FullShamsiDate"].apply(get_season)
    df["MonthNum"]        = df["FullShamsiDate"].apply(_safe_month_num)
    df["WeekOfMonth"]     = df["GregorianDate"].apply(lambda d: (d.day - 1)//7 + 1 if pd.notnull(d) else 0).astype(str)
    return df

def train_and_predict():
    df = load_data_from_db()
    if df.empty:
        raise RuntimeError("Database is empty. Ingest from Excel first.")

    df = _prepare_features(df)

    # X و y
    x_all = df[['ShamsiMonthName','Weekday','Season','MonthNum','WeekOfMonth',
                'grossdiscount','promotionstate']]
    y_all = df['GrossWeight']

    # تقسیم ساده (اگر دیتای کافی داریم)
    test_size = 0.2 if len(df) >= 20 else 0.0
    if test_size > 0:
        x_train, x_test, y_train, y_test = train_test_split(x_all, y_all, test_size=test_size, random_state=42)
    else:
        x_train, y_train = x_all, y_all
        x_test, y_test   = x_all.iloc[:0], y_all.iloc[:0]

    categorical = ['ShamsiMonthName','Weekday','Season','MonthNum','WeekOfMonth']
    preprocessor = ColumnTransformer(
        transformers=[('cat', OneHotEncoder(drop='first', handle_unknown='ignore'), categorical)],
        remainder='passthrough'
    )

    models = {
        "Linear":       LinearRegression(),
        "RandomForest": RandomForestRegressor(n_estimators=140, random_state=42),
        "XGBoost":      XGBRegressor(n_estimators=220, eval_metric='rmse', random_state=42),
        "LightGBM":     LGBMRegressor(n_estimators=220, random_state=42)
    }

    best = {"name": None, "r2": float("-inf"), "pipe": None, "mae": None, "rmse": None}
    for name, model in models.items():
        try:
            pipe = Pipeline([('prep', preprocessor), ('model', model)])
            pipe.fit(x_train, y_train)

            if test_size > 0:
                preds = pipe.predict(x_test)
                r2 = r2_score(y_test, preds)
                mae = mean_absolute_error(y_test, preds)
                rmse = mean_squared_error(y_test, preds, squared=False)
            else:
                preds = pipe.predict(x_train)
                r2 = r2_score(y_train, preds)
                mae = mean_absolute_error(y_train, preds)
                rmse = mean_squared_error(y_train, preds, squared=False)

            if r2 > best["r2"]:
                best.update({"name": name, "r2": r2, "pipe": pipe, "mae": mae, "rmse": rmse})
        except Exception:
            continue

    if best["pipe"] is None:
        raise RuntimeError("No model could be trained.")

    df_pred = df.copy()
    df_pred["Predicted"] = best["pipe"].predict(x_all)
    metrics = {
        "best_model": best["name"],
        "r2": round(float(best["r2"]), 3),
        "mae": round(float(best["mae"]), 3) if best["mae"] is not None else None,
        "rmse": round(float(best["rmse"]), 3) if best["rmse"] is not None else None,
    }
    return metrics, df_pred

def export_predictions_xlsx(df_pred: pd.DataFrame):
    with pd.ExcelWriter(PREDICT_XLSX_PATH, engine='xlsxwriter') as writer:
        df_pred.to_excel(writer, index=False, sheet_name="DB_Data")

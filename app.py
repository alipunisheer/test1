# app.py
# Backend REST API for the HTML/CSS/JS frontend

# --- اختیاری: نصب خودکار وابستگی‌های ضروری در اجرای اول ---
import sys, subprocess
def ensure_packages():
    req = [
        "flask", "flask-cors", "pandas", "jdatetime",
        "scikit-learn", "xgboost", "lightgbm",
        "xlsxwriter", "openpyxl"
    ]
    for pkg in req:
        mod = pkg.replace("-", "_")
        try:
            __import__(mod if mod != "scikit_learn" else "sklearn")
        except ImportError:
            print(f"📦 Installing missing package: {pkg} ...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])
# اگر نمی‌خوای موقع اجرا نصب کند، خط پایین را کامنت کن:
# ensure_packages()
# -----------------------------------------------------------

import os
from flask import Flask, jsonify, request, send_file, send_from_directory
from flask_cors import CORS
from werkzeug.utils import secure_filename

from ml_core import (
    init_db, reset_db, load_excel_to_db, load_data_from_db,
    train_and_predict, export_predictions_xlsx,
    REPORT_PATH, PREDICT_XLSX_PATH,
    apply_promotion_state_from_excel
)

# اگر در index.html مسیرها را /static/... گذاشتی، همین پیکربندی خوب است.
# اگر می‌خواهی فایل‌های static از ریشه / سرو شوند، static_url_path="" بگذار.
app = Flask(__name__, static_folder="static", static_url_path="/static")
CORS(app)

# -------------------- Static & Home --------------------
@app.route("/")
def index():
    # index.html باید داخل پوشه static باشد
    return send_from_directory("static", "index.html")

# -------------------- Status --------------------
@app.route("/api/status", methods=["GET"])
def api_status():
    try:
        df = load_data_from_db()
        return jsonify({"ok": True, "rows_in_db": int(len(df))})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

# -------------------- Ingest Book1.xlsx --------------------
@app.route("/api/ingest", methods=["POST"])
def api_ingest():
    try:
        result = load_excel_to_db()
        if not result:
            return jsonify({"ok": False, "message": "No data ingested."}), 200
        return jsonify({
            "ok": True,
            "stats": result.get("stats", {}),
            "report_available": os.path.exists(REPORT_PATH)
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/download/ingest_report", methods=["GET"])
def api_download_ingest_report():
    if os.path.exists(REPORT_PATH):
        return send_file(REPORT_PATH, as_attachment=True, download_name="ingest_report.xlsx")
    return jsonify({"ok": False, "error": "Report not found."}), 404

# -------------------- Reset DB --------------------
@app.route("/api/reset", methods=["POST"])
def api_reset():
    """
    body: { "drop_file": bool, "ingest_after": bool }
    """
    try:
        data = request.get_json(force=True) or {}
        drop_file = bool(data.get("drop_file", False))
        ingest_after = bool(data.get("ingest_after", False))

        reset_db(drop_file=drop_file)
        out = {"ok": True, "reset_done": True}

        if ingest_after:
            result = load_excel_to_db()
            out["ingested"] = bool(result)
            out["stats"] = (result or {}).get("stats", {})
        return jsonify(out)
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

# -------------------- Train & Predict --------------------
@app.route("/api/train", methods=["GET"])
def api_train():
    try:
        metrics, df_pred = train_and_predict()
        export_predictions_xlsx(df_pred)
        return jsonify({
            "ok": True,
            "metrics": metrics,                         # شامل r2/mae/rmse
            "preview": df_pred.head(20).to_dict(orient="records"),
            "download_ready": os.path.exists(PREDICT_XLSX_PATH)
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/download/predictions", methods=["GET"])
def api_download_predictions():
    if os.path.exists(PREDICT_XLSX_PATH):
        return send_file(PREDICT_XLSX_PATH, as_attachment=True, download_name="sales_prediction.xlsx")
    return jsonify({"ok": False, "error": "Prediction file not found."}), 404

# -------------------- Promo endpoints --------------------
UPLOAD_ALLOWED = {"xlsx", "xls"}

@app.route("/api/promo/status", methods=["GET"])
def promo_status():
    exists = os.path.exists("Promo.xlsx")
    return jsonify({"ok": True, "exists": bool(exists)})

@app.route("/api/promo/upload", methods=["POST"])
def promo_upload():
    # آپلود فایل پرومو → ذخیره به نام Promo.xlsx → اعمال promotionstate
    try:
        if "file" not in request.files:
            return jsonify({"ok": False, "error": "No file part"}), 400
        f = request.files["file"]
        if not f.filename:
            return jsonify({"ok": False, "error": "Empty filename"}), 400
        ext = f.filename.rsplit(".", 1)[-1].lower()
        if ext not in UPLOAD_ALLOWED:
            return jsonify({"ok": False, "error": "Only .xlsx/.xls allowed"}), 400

        fname = secure_filename("Promo.xlsx")
        save_path = os.path.join(os.getcwd(), fname)
        f.save(save_path)

        result = apply_promotion_state_from_excel()
        return jsonify({"ok": True, "saved_as": fname, "result": result})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/promo/apply", methods=["POST"])
def promo_apply():
    # اگر فایل Promo.xlsx قبلاً وجود دارد، دوباره promotionstate را اعمال کن
    try:
        if not os.path.exists("Promo.xlsx"):
            return jsonify({"ok": False, "error": "Promo.xlsx not found"}), 404
        result = apply_promotion_state_from_excel()
        return jsonify({"ok": True, "result": result})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

# -------------------- Main --------------------
if __name__ == "__main__":
    init_db()
    app.run(host="0.0.0.0", port=8000, debug=True)

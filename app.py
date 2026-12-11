import hashlib
import io
import json
import os
import re
import shutil
from flask import Flask, jsonify, render_template, request, send_file
import openpyxl

app = Flask(__name__)

DEFAULT_SOURCE_DIR = r"D:\work\doc\发票\发票\可用发票"
CACHE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "invoice_ocr_cache.json")

_ocr_engine = None


def get_ocr_engine():
    global _ocr_engine
    if _ocr_engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _ocr_engine = RapidOCR()
    return _ocr_engine


def load_cache() -> dict:
    if os.path.exists(CACHE_FILE):
        try:
            with open(CACHE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_cache(cache: dict):
    try:
        with open(CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def file_fingerprint(filepath: str) -> str:
    st = os.stat(filepath)
    raw = f"{filepath}|{st.st_size}|{st.st_mtime_ns}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def extract_text_from_pdf(filepath: str) -> str:
    from pypdf import PdfReader
    reader = PdfReader(filepath)
    texts = []
    for page in reader.pages:
        txt = page.extract_text() or ""
        if txt.strip():
            texts.append(txt)
    combined = "\n".join(texts).strip()
    if len(combined) >= 15:
        return combined

    # 若为扫描件/图片型 PDF，提取内嵌图片走 OCR
    ocr_texts = []
    engine = get_ocr_engine()
    for page in reader.pages:
        for img_file in getattr(page, "images", []):
            res, _ = engine(img_file.data)
            if res:
                ocr_texts.extend([line[1] for line in res])
    return "\n".join(ocr_texts).strip()


def extract_text_from_image(filepath: str) -> str:
    engine = get_ocr_engine()
    res, _ = engine(filepath)
    if not res:
        return ""
    return "\n".join([line[1] for line in res]).strip()


def parse_invoice_fields_from_text(text: str):
    """从发票正文（PDF文本或OCR文本）中提取发票号码/编码和价税合计金额"""
    if not text:
        return None, None

    normalized = text.replace("￥", "¥").replace("：", ":")

    # 1. 提取发票编码（全电发票为 20 位数字；传统发票通常为 8~12 位数字）
    code = None
    m_num_label = re.search(r"发票号码\s*:?\s*(\d{8,20})", normalized)
    if m_num_label:
        code = m_num_label.group(1)
    if not code:
        m20 = re.search(r"(?<!\d)(\d{20})(?!\d)", normalized)
        if m20:
            code = m20.group(1)
    if not code:
        m_code_label = re.search(r"发票代码\s*:?\s*(\d{10,12})", normalized)
        m_no_label = re.search(r"(?:号码|No\.?)\s*:?\s*(\d{8,12})", normalized, re.IGNORECASE)
        if m_code_label and m_no_label:
            code = f"{m_code_label.group(1)}_{m_no_label.group(1)}"
        elif m_no_label:
            code = m_no_label.group(1)

    # 2. 提取价税合计（小写）金额
    amount = None
    # 优先匹配“价税合计”附近的 ¥/￥ 金额或小写金额
    m_jshj = re.search(
        r"价税合计[\s\S]{0,60}?(?:小写[\s\S]{0,20}?)?[¥￥]\s*(\d+(?:\.\d{1,2})?)",
        normalized,
    )
    if m_jshj:
        amount = round(float(m_jshj.group(1)), 2)

    if amount is None:
        m_xiaoxie = re.search(r"\(?小写\)?\s*[¥￥]?\s*(\d+\.\d{2})", normalized)
        if m_xiaoxie:
            amount = round(float(m_xiaoxie.group(1)), 2)

    if amount is None:
        # 查找所有带货币符号 ¥/￥ 的金额，通常价税合计是其中最大的一个
        yen_vals = [float(x) for x in re.findall(r"[¥￥]\s*(\d+\.\d{2})", normalized)]
        if yen_vals:
            amount = round(max(yen_vals), 2)

    if amount is None:
        # 兜底：匹配“合计”或“总计”后的两位小数
        m_total = re.findall(r"(?:合计|总计|实付|金额)\s*:?\s*[¥￥]?\s*(\d+\.\d{2})", normalized)
        if m_total:
            amount = round(max(float(x) for x in m_total), 2)

    return code, amount


def fallback_from_filename(filename: str):
    """当文件内容无法识别出字段时的兜底解析"""
    stem = os.path.splitext(filename)[0]
    code = None
    m20 = re.search(r"(?<!\d)(\d{20})(?!\d)", stem)
    if m20:
        code = m20.group(1)
    else:
        mdz = re.search(r"dzfp_(\d{10,24})", stem)
        code = mdz.group(1) if mdz else stem

    amount = None
    if re.fullmatch(r"\d+(?:\.\d+)?", stem.strip()):
        amount = round(float(stem.strip()), 2)
    else:
        m_yuan = re.findall(r"(?<!\d)(\d+(?:\.\d{1,2})?)\s*元", stem)
        if m_yuan:
            amount = round(float(m_yuan[-1]), 2)
        else:
            cleaned = re.sub(r"(?<!\d)\d{12,}(?!\d)", " ", stem)
            cleaned = re.sub(r"(?<!\d)(?:19|20)\d{6}(?:\d{6})?(?!\d)", " ", cleaned)
            decimals = re.findall(r"(?<!\d)(\d+\.\d{1,2})(?!\d)", cleaned)
            if decimals:
                amount = round(float(decimals[-1]), 2)
    return code, amount


def parse_single_invoice(filepath: str, cache: dict):
    fp = file_fingerprint(filepath)
    if fp in cache:
        return cache[fp]

    filename = os.path.basename(filepath)
    ext = os.path.splitext(filename)[1].lower()
    text = ""
    source_type = "文件内容"

    try:
        if ext == ".pdf":
            text = extract_text_from_pdf(filepath)
        elif ext in {".jpg", ".jpeg", ".png", ".bmp", ".webp"}:
            text = extract_text_from_image(filepath)
    except Exception as e:
        source_type = f"解析异常({e})"

    code, amount = parse_invoice_fields_from_text(text)
    fb_code, fb_amount = fallback_from_filename(filename)

    if not code:
        code = fb_code
        if amount is not None:
            source_type = "内容金额+文件名编码"
    if amount is None:
        amount = fb_amount
        source_type = "文件名兜底" if amount is not None else "未识别"

    record = {
        "code": code or os.path.splitext(filename)[0],
        "amount": amount,
        "parse_source": source_type,
    }
    cache[fp] = record
    return record


def scan_invoices(source_dir: str, force_refresh: bool = False):
    if not os.path.isdir(source_dir):
        raise FileNotFoundError(f"源目录不存在: {source_dir}")

    cache = {} if force_refresh else load_cache()
    items = []
    for idx, entry in enumerate(sorted(os.listdir(source_dir))):
        full_path = os.path.join(source_dir, entry)
        if not os.path.isfile(full_path):
            continue
        info = parse_single_invoice(full_path, cache)
        items.append({
            "id": idx,
            "filename": entry,
            "code": info["code"],
            "amount": info["amount"],
            "parse_source": info.get("parse_source", "文件内容"),
            "path": full_path,
        })
    save_cache(cache)
    return items


def find_best_combination_min_excess(invoices: list, target_amount: float):
    """找出累加金额 >= target_amount 且超出金额最少的发票组合"""
    valid = [inv for inv in invoices if inv["amount"] is not None and inv["amount"] > 0]
    target_cents = int(round(target_amount * 100))

    if target_cents <= 0:
        return {
            "matched": [],
            "total_amount": 0.0,
            "excess_amount": 0.0,
            "reached_target": True,
        }

    item_cents = [int(round(inv["amount"] * 100)) for inv in valid]
    max_possible = sum(item_cents)

    if max_possible < target_cents:
        return {
            "matched": valid,
            "total_amount": round(max_possible / 100.0, 2),
            "excess_amount": round((max_possible - target_cents) / 100.0, 2),
            "reached_target": False,
        }

    INF = 10**9
    dp_count = [INF] * (max_possible + 1)
    parent_sum = [-1] * (max_possible + 1)
    parent_idx = [-1] * (max_possible + 1)
    dp_count[0] = 0

    for i, c in enumerate(item_cents):
        for s in range(max_possible - c, -1, -1):
            if dp_count[s] == INF:
                continue
            ns = s + c
            cand_cnt = dp_count[s] + 1
            if cand_cnt < dp_count[ns]:
                dp_count[ns] = cand_cnt
                parent_sum[ns] = s
                parent_idx[ns] = i

    best_s = None
    for s in range(target_cents, max_possible + 1):
        if dp_count[s] != INF:
            best_s = s
            break

    chosen_indices = []
    cur = best_s
    while cur > 0 and parent_idx[cur] != -1:
        chosen_indices.append(parent_idx[cur])
        cur = parent_sum[cur]

    chosen_indices.reverse()
    matched = [valid[i] for i in chosen_indices]

    return {
        "matched": matched,
        "total_amount": round(best_s / 100.0, 2),
        "excess_amount": round((best_s - target_cents) / 100.0, 2),
        "reached_target": True,
    }


@app.route("/")
def index():
    return render_template("index.html", default_source_dir=DEFAULT_SOURCE_DIR)


@app.route("/api/invoices", methods=["POST"])
def api_invoices():
    data = request.get_json(force=True) or {}
    source_dir = data.get("source_dir") or DEFAULT_SOURCE_DIR
    force_refresh = bool(data.get("force_refresh", False))
    try:
        items = scan_invoices(source_dir, force_refresh=force_refresh)
        return jsonify({"ok": True, "invoices": items})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/match", methods=["POST"])
def api_match():
    data = request.get_json(force=True) or {}
    source_dir = data.get("source_dir") or DEFAULT_SOURCE_DIR
    try:
        target_amount = float(data.get("target_amount", 0))
    except (TypeError, ValueError):
        return jsonify({"ok": False, "error": "请输入有效的目标总金额"}), 400

    try:
        items = scan_invoices(source_dir, force_refresh=False)
        result = find_best_combination_min_excess(items, target_amount)
        return jsonify({
            "ok": True,
            "target_amount": round(target_amount, 2),
            "total_amount": result["total_amount"],
            "excess_amount": result["excess_amount"],
            "reached_target": result["reached_target"],
            "matched": result["matched"],
            "all_invoices": items,
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/move", methods=["POST"])
def api_move():
    data = request.get_json(force=True) or {}
    source_dir = data.get("source_dir") or DEFAULT_SOURCE_DIR
    target_dir = (data.get("target_dir") or "").strip()
    filenames = data.get("filenames") or []

    if not target_dir:
        return jsonify({"ok": False, "error": "请填写目标目录路径"}), 400
    if not filenames:
        return jsonify({"ok": False, "error": "没有可移动的发票文件"}), 400

    try:
        os.makedirs(target_dir, exist_ok=True)
        moved = []
        for fname in filenames:
            src = os.path.join(source_dir, fname)
            if not os.path.exists(src):
                continue
            dst = os.path.join(target_dir, fname)
            if os.path.exists(dst):
                base, ext = os.path.splitext(fname)
                counter = 1
                while os.path.exists(os.path.join(target_dir, f"{base}_{counter}{ext}")):
                    counter += 1
                dst = os.path.join(target_dir, f"{base}_{counter}{ext}")
            shutil.move(src, dst)
            moved.append({"from": src, "to": dst})

        return jsonify({"ok": True, "moved_count": len(moved), "moved": moved})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/export-excel", methods=["POST"])
def api_export_excel():
    data = request.get_json(force=True) or {}
    matched = data.get("matched") or []

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "匹配发票明细"

    ws.append(["发票编码", "金额", "原文件名"])

    total = 0.0
    for item in matched:
        code = item.get("code", "")
        amt = item.get("amount")
        fname = item.get("filename", "")
        ws.append([code, amt if amt is not None else "", fname])
        if isinstance(amt, (int, float)):
            total += float(amt)

    ws.append(["合计", round(total, 2), ""])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    return send_file(
        buf,
        as_attachment=True,
        download_name="匹配发票编码与金额.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)

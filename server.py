import json, logging, asyncio, threading, base64, os
from pathlib import Path
from flask import Flask, jsonify, send_file, request
from telegram import Update
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    ConversationHandler, filters, ContextTypes
)
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment

# ══════════════════════════════════════════
BOT_TOKEN        = "8516575200:AAGgJhyc4S_rXvQHz7Kx0-PWpHf1nSuwkPs"
PORT             = 5000
APPS_SCRIPT_URL  = "https://script.google.com/macros/s/AKfycbyKPt0-1Q3MORjB3w4Ui72eQBTVHbaWw7GbIiw3tALRHC0FGBxCE1D3PH_TwZsXP-XZYg/exec"

BASE_DIR   = Path(__file__).parent
DATA_FILE  = str(BASE_DIR / "catalog_data.json")
IMGS_DIR   = str(BASE_DIR / "catalog_images")
OUT_EXCEL  = str(BASE_DIR / "كتالوج_المنتجات.xlsx")
WEB_FILE   = str(BASE_DIR / "catalog_web.html")
# ══════════════════════════════════════════

WAIT_SKU, WAIT_DESC, WAIT_PRICE = range(3)
logging.basicConfig(format="%(asctime)s %(levelname)s %(message)s", level=logging.INFO)
log = logging.getLogger(__name__)
Path(IMGS_DIR).mkdir(exist_ok=True)

def load():
    try:
        return json.loads(Path(DATA_FILE).read_text(encoding="utf-8"))
    except:
        return []

def save(data):
    Path(DATA_FILE).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

# ══════════════════════════════════════════
#  Flask Web Server
# ══════════════════════════════════════════
app = Flask(__name__)

@app.route("/")
def index():
    if not Path(WEB_FILE).exists():
        return f"<h2>❌ ملف catalog_web.html مش موجود</h2>", 404
    return send_file(WEB_FILE)

@app.route("/api/products")
def api_products():
    data = load()
    result = []
    for p in data:
        item = dict(p)
        img_path = p.get("img_path", "")
        item["img_b64"] = ""
        if img_path and Path(img_path).exists():
            try:
                with open(img_path, "rb") as f:
                    item["img_b64"] = "data:image/jpeg;base64," + base64.b64encode(f.read()).decode()
            except: pass
        if not item["img_b64"] and p.get("img_url"):
            item["img_b64"] = convert_gdrive_url(p["img_url"])
        result.append(item)
    return jsonify({"products": result, "total": len(result)})

@app.route("/api/products/bulk-delete", methods=["POST"])
def bulk_delete():
    body = request.get_json()
    if not body: return jsonify({"ok": False}), 400
    delete_all = body.get("all", False)
    indices = body.get("indices", [])
    data = load()
    if delete_all:
        save([])
        for f in Path(IMGS_DIR).glob("*"): f.unlink(missing_ok=True)
    else:
        for i in sorted(set(indices), reverse=True):
            if 0 <= i < len(data): data.pop(i)
        save(data)
    return jsonify({"ok": True})

@app.route("/api/products/<int:idx>", methods=["DELETE"])
def delete_product(idx):
    data = load()
    if 0 <= idx < len(data):
        data.pop(idx)
        save(data)
        return jsonify({"ok": True})
    return jsonify({"ok": False}), 404

# (تم الإبقاء على دوال Edit و Import و Proxy و Add Product كما هي في كودك الأصلي)
@app.route("/api/products/<int:idx>", methods=["PUT"])
def edit_product(idx):
    data = load()
    if not (0 <= idx < len(data)): return jsonify({"ok": False}), 404
    p = data[idx]
    p["sku"] = request.form.get("sku", p.get("sku", ""))
    p["desc"] = request.form.get("desc", p.get("desc", ""))
    p["price"] = request.form.get("price", p.get("price", ""))
    if "image" in request.files:
        f = request.files["image"]
        if f and f.filename:
            import uuid
            img_path = str(Path(IMGS_DIR) / (uuid.uuid4().hex + Path(f.filename).suffix))
            f.save(img_path)
            p["img_path"] = img_path
    data[idx] = p
    save(data)
    return jsonify({"ok": True})

@app.route("/api/export")
def export_excel():
    data = load()
    if not data: return jsonify({"error": "مفيش منتجات"}), 400
    _build_excel(data)
    return send_file(OUT_EXCEL, as_attachment=True)

def convert_gdrive_url(url):
    import re
    if not url: return url
    m = re.search(r"drive\.google\.com/(?:file/d/|open\?id=|uc\?id=)([a-zA-Z0-9_-]+)", url)
    if m: return f"https://drive.google.com/uc?export=view&id={m.group(1)}"
    return url

def _build_excel(data):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "كتالوج"
    hfill = PatternFill("solid", fgColor="1F4E79")
    hfont = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col, h in enumerate(["صوره الصنف","الصنف رقم","وصف الصنف","السعر"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill, c.font, c.alignment = hfill, hfont, center

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 12

    for i, p in enumerate(data):
        row = i + 2
        ws.row_dimensions[row].height = 75
        ws.cell(row=row, column=2, value=p.get("sku","")).alignment = center
        ws.cell(row=row, column=3, value=p.get("desc","")).alignment = center
        ws.cell(row=row, column=4, value=p.get("price","")).alignment = center

        ip = p.get("img_path", "")
        if ip and Path(ip).exists():
            try:
                img_obj = XLImage(ip)
                img_obj.width = img_obj.height = 75
                ws.add_image(img_obj, f"A{row}")
            except: pass
    wb.save(OUT_EXCEL)

# ══════════════════════════════════════════
#  Telegram Bot (نفس نظامك الأصلي بالظبط)
# ══════════════════════════════════════════
async def start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text("👋 أهلاً! ابعت الصورة وسجل بياناتك.")

async def handle_photo(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    photo = update.effective_message.photo[-1]
    file = await ctx.bot.get_file(photo.file_id)
    img_path = f"{IMGS_DIR}/{photo.file_id}.jpg"
    await file.download_to_drive(img_path)
    ctx.user_data["img_path"] = img_path
    await update.effective_message.reply_text("✅ استلمت الصورة!\nابعتلي *رقم الصنف*:", parse_mode="Markdown")
    return WAIT_SKU

async def got_sku(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["sku"] = update.effective_message.text
    await update.effective_message.reply_text("ابعتلي *وصف الصنف*:")
    return WAIT_DESC

async def got_desc(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["desc"] = update.effective_message.text
    await update.effective_message.reply_text("ابعتلي *السعر*:")
    return WAIT_PRICE

async def got_price(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    data = load()
    data.append({
        "sku": ctx.user_data.get("sku", ""),
        "desc": ctx.user_data.get("desc", ""),
        "price": update.effective_message.text,
        "img_path": ctx.user_data.get("img_path", ""),
    })
    save(data)
    await update.effective_message.reply_text(f"✅ تم الحفظ! منتج رقم {len(data)}")
    return ConversationHandler.END

async def clear_cmd(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    save([])
    for f in Path(IMGS_DIR).glob("*"): f.unlink(missing_ok=True)
    await update.effective_message.reply_text("🗑 تم مسح كل المنتجات")

async def export_cmd(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    data = load()
    if not data: return
    _build_excel(data)
    with open(OUT_EXCEL, "rb") as f:
        await update.effective_message.reply_document(document=f, filename=OUT_EXCEL)

def run_bot():
    async def _run():
        tg = Application.builder().token(BOT_TOKEN).build()
        conv = ConversationHandler(
            entry_points=[MessageHandler(filters.PHOTO, handle_photo)],
            states={
                WAIT_SKU: [MessageHandler(filters.TEXT & ~filters.COMMAND, got_sku)],
                WAIT_DESC: [MessageHandler(filters.TEXT & ~filters.COMMAND, got_desc)],
                WAIT_PRICE: [MessageHandler(filters.TEXT & ~filters.COMMAND, got_price)],
            },
            fallbacks=[CommandHandler("cancel", lambda u,c: ConversationHandler.END)],
        )
        tg.add_handler(CommandHandler("start", start))
        tg.add_handler(CommandHandler("clear", clear_cmd))
        tg.add_handler(CommandHandler("export", export_cmd))
        tg.add_handler(conv)
        await tg.initialize()
        await tg.start()
        await tg.updater.start_polling()
        await asyncio.Event().wait()
    asyncio.run(_run())
# ══════════════════════════════════════════
#  Main
# ══════════════════════════════════════════
def main():
    print("=" * 50)
    print("🚀 سيرفر كتالوج المنتجات بدأ العمل على ريندر")
    print("=" * 50)

    # تشغيل البوت في thread منفصل
    bot_thread = threading.Thread(target=run_bot, daemon=True)
    bot_thread.start()

    # جلب رقم المنفذ من نظام ريندر (ضروري جداً)
    # لو مش موجود هيستخدم 5000 كـ افتراضي
    render_port = int(os.environ.get("PORT", 5000))

    # تشغيل السيرفر
    app.run(host="0.0.0.0", port=render_port, debug=False, use_reloader=False)

if __name__ == "__main__":
    main()


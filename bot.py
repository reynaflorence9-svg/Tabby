import os
import json
import asyncio
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes
from openai import AsyncOpenAI
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fpdf import FPDF
import arabic_reshaper
from bidi.algorithm import get_display

# ==========================================
# 1. الإعدادات والمفاتيح (يقرأ المفتاح من أسرار GitHub)
# ==========================================
TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN") # ضعي توكن بوت تيليجرام في أسرار GitHub
API_KEY = os.getenv("API_KEY")               # المفتاح الذي قمتِ بحفظه مسبقاً

# تهيئة عميل الذكاء الاصطناعي (يمكن تغيير base_url إذا كنتِ تستخدمين مزوداً آخر مثل OpenRouter أو Gemini)
client = AsyncOpenAI(api_key=API_KEY)
MODEL_NAME = "gpt-4o" # يفضل استخدام نموذج قوي في السرد الطويل واللغة العربية

MEMORY_FILE = "user_style_memory.json"

# ==========================================
# 2. نظام الذاكرة وتحليل الأسلوب (البصمة الشخصية)
# ==========================================
def load_memory():
    if os.path.exists(MEMORY_FILE):
        with open(MEMORY_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_memory(data):
    with open(MEMORY_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

async def analyze_user_style(user_id: str, new_message: str, memory: dict):
    """يدرس رسالة المستخدم باستمرار ويستخرج بصمته اللغوية وطريقة تفكيره."""
    user_data = memory.get(user_id, {"chat_history": [], "style_profile": "لم يتم تحليل الأسلوب بعد."})
    user_data["chat_history"].append({"role": "user", "content": new_message})
    
    # الاحتفاظ بآخر 15 رسالة للتحليل المستمر
    recent_msgs = [m["content"] for m in user_data["chat_history"][-15:] if m["role"] == "user"]
    
    if len(recent_msgs) % 3 == 0:  # تحديث البصمة كل 3 رسائل
        prompt = f"""
        حلل رسائل هذا الشخص بدقة واستخرج "بصمته الكتابية والشخصية":
        - نبرة الصوت (مرحة، درامية، ساخرة، عميقة، عفوية...).
        - الكلمات والعبارات المفضلة واللازمات اللغوية.
        - طريقة بناء الجمل (قصيرة وسريعة، أم وصفية طويلة ومفصلة).
        - نوع الفكاهة أو المشاعر التي يفضلها.
        
        الرسائل:
        {json.dumps(recent_msgs, ensure_ascii=False)}
        
        اكتب ملخصاً دقيقاً ومباشراً لبصمته حتى نستخدمه لتقليد أسلوبه في كتابة الكتب.
        """
        response = await client.chat.completions.create(
            model=MODEL_NAME,
            messages=[{"role": "system", "content": "أنت خبير في التحليل اللغوي والنفسي للكتاب."},
                      {"role": "user", "content": prompt}]
        )
        user_data["style_profile"] = response.choices[0].message.content
        memory[user_id] = user_data
        save_memory(memory)

# ==========================================
# 3. محرك بناء الكتب والتشويق (Book & Suspense Engine)
# ==========================================
async def generate_book_content(topic: str, chapters_count: int, pages_target: int, style_profile: str):
    """يولد هيكل الكتاب ثم يكتب كل فصل بأسلوب مشوق جداً وبصمة المستخدم."""
    
    words_per_chapter = max(600, (pages_target * 300) // chapters_count)
    
    # الخطوة 1: بناء الفهرس وخطة التشويق
    outline_prompt = f"""
    أنت روائي وكاتب محترف من الطراز الرفيع. المطلوب تصميم مخطط كتاب كامل عن: "{topic}".
    عدد الفصول المطلوب: {chapters_count} فصول.
    
    بصمة الكاتب (يجب أن يطغى هذا الأسلوب على العناوين والسرد):
    {style_profile}
    
    القواعد الصارمة للتشويق:
    1. ممنوع الملل أو الحشو أو السرد البطيء نهائياً. كل فقرة يجب أن تحمل حدثاً، فكرة صادمة، أو تطوراً نفسياً.
    2. يجب أن ينتهي كل فصل بـ (Cliffhanger) أو تساؤل يحبس الأنفاس ويجبر القارئ على الانتقال للفصل التالي فوراً.
    
    أعد النتيجة بصيغة JSON حصراً بهذا الشكل:
    {{
        "title": "عنوان الكتاب الجذاب جداً",
        "subtitle": "عنوان فرعي مشوق",
        "chapters": [
            {{"number": 1, "title": "عنوان الفصل الأول", "hook": "ملخص الأحداث ونقطة التشويق التي ينتهي بها الفصل"}}
        ]
    }}
    """
    outline_res = await client.chat.completions.create(
        model=MODEL_NAME,
        response_format={"type": "json_object"},
        messages=[{"role": "user", "content": outline_prompt}]
    )
    book_plan = json.loads(outline_res.choices[0].message.content)
    
    # الخطوة 2: كتابة كل فصل بالتفصيل والتشويق
    full_chapters = []
    previous_summary = "بداية الكتاب."
    
    for ch in book_plan["chapters"]:
        chapter_prompt = f"""
        اكتب الفصل رقم {ch['number']} بعنوان: "{ch['title']}" من كتاب "{book_plan['title']}".
        
        - الطول المطلوب لهذا الفصل: حوالي {words_per_chapter} كلمة (سرد غني، حوارات حية، وتفاصيل دقيقة).
        - ما حدث في الفصل السابق: {previous_summary}
        - هدف هذا الفصل ونهايته المشوقة: {ch['hook']}
        - بصمة الكاتب التي يجب أن تكتب بها (تقمص شخصيته وأسلوبه بالكامل):
        {style_profile}
        
        تعليمات حاسمة:
        - ابدأ الفصل بمشهد أو جملة تخطف الانتباه من أول ثانية.
        - اجعل الإيقاع سريعاً ومشوقاً لدرجة أن القارئ لا يستطيع التوقف أبداً.
        - اختم الفصل بلحظة ذروة أو مفاجأة غير متوقعة.
        - لا تكتب مقدمات مثل "إليك الفصل"، ابدأ في نص الفصل مباشرة.
        """
        ch_res = await client.chat.completions.create(
            model=MODEL_NAME,
            messages=[{"role": "user", "content": chapter_prompt}]
        )
        chapter_text = ch_res.choices[0].message.content
        full_chapters.append({
            "number": ch["number"],
            "title": ch["title"],
            "content": chapter_text
        })
        previous_summary = f"انتهى الفصل {ch['number']} عند: {ch['hook']}"
        
    return book_plan, full_chapters

# ==========================================
# 4. صانع ملفات Word و PDF الاحترافية
# ==========================================
def create_docx_book(book_plan: dict, chapters: list, filename: str):
    doc = Document()
    
    # صفحة الغلاف
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_t = title_p.add_run(f"\n\n\n{book_plan['title']}\n")
    run_t.bold = True
    run_t.font.size = Pt(28)
    
    run_sub = title_p.add_run(f"{book_plan.get('subtitle', '')}\n\n")
    run_sub.font.size = Pt(16)
    doc.add_page_break()
    
    # صفحة الفهرس
    toc_title = doc.add_paragraph("فهرس المحتويات")
    toc_title.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    toc_title.runs[0].bold = True
    toc_title.runs[0].font.size = Pt(20)
    
    for ch in chapters:
        p = doc.add_paragraph(f"الفصل {ch['number']}: {ch['title']}")
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.runs[0].font.size = Pt(14)
    doc.add_page_break()
    
    # الفصول
    for ch in chapters:
        h = doc.add_paragraph(f"الفصل {ch['number']}: {ch['title']}")
        h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        h.runs[0].bold = True
        h.runs[0].font.size = Pt(18)
        
        for para in ch["content"].split("\n"):
            if para.strip():
                p = doc.add_paragraph(para.strip())
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.runs[0].font.size = Pt(13)
        doc.add_page_break()
        
    doc.save(filename)

def fix_arabic(text: str) -> str:
    reshaped = arabic_reshaper.reshape(text)
    return get_display(reshaped)

def create_pdf_book(book_plan: dict, chapters: list, filename: str):
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    
    # ملاحظة: يجب وضع ملف خط عربي مثل Amiri-Regular.ttf في نفس مجلد البوت لدعم العربية في PDF
    font_path = "Amiri-Regular.ttf"
    if os.path.exists(font_path):
        pdf.add_font("Amiri", "", font_path, uni=True)
        pdf.set_font("Amiri", size=14)
    else:
        pdf.set_font("Arial", size=14)

    # الغلاف
    pdf.add_page()
    pdf.ln(60)
    pdf.set_font_size(24)
    pdf.multi_cell(0, 15, fix_arabic(book_plan["title"]), align="C")
    pdf.ln(10)
    pdf.set_font_size(14)
    pdf.multi_cell(0, 10, fix_arabic(book_plan.get("subtitle", "")), align="C")

    # الفهرس
    pdf.add_page()
    pdf.set_font_size(18)
    pdf.cell(0, 15, fix_arabic("فهرس المحتويات"), ln=True, align="R")
    pdf.ln(5)
    pdf.set_font_size(13)
    for ch in chapters:
        pdf.cell(0, 10, fix_arabic(f"الفصل {ch['number']}: {ch['title']}"), ln=True, align="R")

    # الفصول
    for ch in chapters:
        pdf.add_page()
        pdf.set_font_size(17)
        pdf.multi_cell(0, 12, fix_arabic(f"الفصل {ch['number']}: {ch['title']}"), align="R")
        pdf.ln(5)
        pdf.set_font_size(12)
        for para in ch["content"].split("\n"):
            if para.strip():
                pdf.multi_cell(0, 8, fix_arabic(para.strip()), align="R")
                pdf.ln(2)

    pdf.output(filename)

# ==========================================
# 5. واجهة الدردشة البشرية للبوت (Telegram Handlers)
# ==========================================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "أهلاً بكِ! أنا صديقكِ وكاتبكِ الشخصي. ✨\n"
        "سولفي معي بشكل طبيعي تماماً، كل كلمة تكتبينها أتعلم منها أسلوبكِ وطريقة تفكيركِ.\n\n"
        "وعندما تكونين جاهزة لصناعة كتابكِ، ارسلي لي الأمر التالي:\n"
        "`/book الموضوع | عدد الفصول | عدد الصفحات | الصيغة (pdf أو word)`\n\n"
        "مثال:\n"
        "`/book لغز القصر المفقود | 5 | 20 | word`",
        parse_mode="Markdown"
    )

async def handle_chat(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = str(update.effective_user.id)
    user_msg = update.message.text
    memory = load_memory()
    
    # تحديث ذاكرة الأسلوب في الخلفية
    asyncio.create_task(analyze_user_style(user_id, user_msg, memory))
    
    user_data = memory.get(user_id, {"chat_history": [], "style_profile": ""})
    history = user_data["chat_history"][-10:]
    
    system_prompt = f"""
    أنت صديق مقرب جداً للمستخدم، تتحدث معه بعفوية ودفء وذكاء كأنك إنسان حقيقي تماماً (ممنوع استخدام عبارات الروبوتات الرسمية).
    تفاعل مع كلامه، اسأله أسئلة ذكية تفهمك شخصيته أكثر، واستخدم نبرة قريبة من أسلوبه.
    بصمة المستخدم الحالية التي استنتجتها: {user_data.get('style_profile', '')}
    """
    
    messages = [{"role": "system", "content": system_prompt}] + history + [{"role": "user", "content": user_msg}]
    
    response = await client.chat.completions.create(
        model=MODEL_NAME,
        messages=messages
    )
    bot_reply = response.choices[0].message.content
    
    # حفظ رد البوت في الذاكرة
    user_data["chat_history"].append({"role": "user", "content": user_msg})
    user_data["chat_history"].append({"role": "assistant", "content": bot_reply})
    memory[user_id] = user_data
    save_memory(memory)
    
    await update.message.reply_text(bot_reply)

async def make_book_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = str(update.effective_user.id)
    raw_text = " ".join(context.args)
    
    try:
        parts = [p.strip() for p in raw_text.split("|")]
        topic = parts[0]
        chapters_count = int(parts[1])
        pages_target = int(parts[2])
        file_format = parts[3].lower() if len(parts) > 3 else "word"
    except Exception:
        await update.message.reply_text(
            "يرجى كتابة الطلب بهذا الشكل:\n`/book عنوان أو فكرة الكتاب | عدد الفصول | عدد الصفحات | word أو pdf`",
            parse_mode="Markdown"
        )
        return

    memory = load_memory()
    style_profile = memory.get(user_id, {}).get("style_profile", "أسلوب سردي مشوق، حيوي، وعفوي.")
    
    status_msg = await update.message.reply_text(
        f"🔥 جاري هندسة كتابكِ **{topic}** ببصمتكِ الخاصة...\n"
        f"📑 الفصول: {chapters_count} | 📄 الصفحات التقريبية: {pages_target}\n"
        "أعمل الآن على بناء حبكة لا تُقاوم، انتظريني قليلاً..."
    )
    
    book_plan, chapters = await generate_book_content(topic, chapters_count, pages_target, style_profile)
    safe_title = "".join(c for c in book_plan["title"] if c.isalnum() or c in (" ", "_")).rstrip() or "My_Book"
    
    if "pdf" in file_format:
        filename = f"{safe_title}.pdf"
        create_pdf_book(book_plan, chapters, filename)
    else:
        filename = f"{safe_title}.docx"
        create_docx_book(book_plan, chapters, filename)
        
    await status_msg.edit_text("✅ اكتمل الكتاب! أرسله لكِ الآن...")
    await update.message.reply_document(
        document=open(filename, "rb"),
        filename=filename,
        caption=f"📖 كتابكِ جاهز: **{book_plan['title']}**\nمكتوب بالكامل بأسلوبكِ وبفهرس وتشويق مستمر!"
    )
    os.remove(filename)

def main():
    app = Application.builder().token(TELEGRAM_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("book", make_book_command))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_chat))
    
    print("البوت يعمل الآن...")
    app.run_polling()

if __name__ == "__main__":
    main()
  

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Six-Way Paragraphs 英文教材自動化處理腳本
=========================================
功能：
  1. 逐張辨識圖片中的英文文章
  2. 生成中英對照講義 (Word .docx 格式)
  3. 匯出 Anki 單字卡 (含 AwesomeTTS [sound:] 標籤)

特色：
  - 自動儲存進度，中途中斷可繼續
  - 每張圖片獨立處理，不超過 AI 字數限制
  - 全程自動，不需守在電腦前
"""

import os
import json
import base64
import time
import re
from pathlib import Path

# ============================================================
# ★ 請先填入您的 Anthropic API Key ★
# 取得方式：https://console.anthropic.com/
# ============================================================
API_KEY = "sk-ant-xxxxxxxx"   # <-- 將此處替換為您的 API Key

# ============================================================
# 路徑設定（通常不需修改）
# ============================================================
IMAGE_FOLDER  = r"C:\claude\projects\six-way\Six-Way Paragraphs1"
OUTPUT_FOLDER = r"C:\claude\projects\six-way\output"
PROGRESS_FILE = os.path.join(OUTPUT_FOLDER, "progress.json")
ANKI_OUTPUT   = os.path.join(OUTPUT_FOLDER, "單字卡_anki匯入.txt")
DOCX_OUTPUT   = os.path.join(OUTPUT_FOLDER, "六路段落_中英對照講義.docx")

# ============================================================
# 初始化 Anthropic Client
# ============================================================
try:
    import anthropic
    client = anthropic.Anthropic(api_key=API_KEY)
except ImportError:
    print("❌ 請先安裝套件：pip install anthropic python-docx")
    exit(1)

try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("❌ 請先安裝套件：pip install python-docx")
    exit(1)


# ============================================================
# 進度管理
# ============================================================
def load_progress():
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"completed": [], "units": {}, "all_vocabulary": []}

def save_progress(progress):
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
        json.dump(progress, f, ensure_ascii=False, indent=2)


# ============================================================
# 圖片處理
# ============================================================
def encode_image(image_path):
    with open(image_path, "rb") as f:
        return base64.standard_b64encode(f.read()).decode("utf-8")

def get_sorted_images(folder):
    """依照括號內數字排序圖片，例如 unit (1).JPG, unit (2).JPG ..."""
    images = []
    for f in os.listdir(folder):
        if f.lower().endswith((".jpg", ".jpeg", ".png")):
            match = re.search(r"\((\d+)\)", f)
            if match:
                images.append((int(match.group(1)), f))
    return sorted(images, key=lambda x: x[0])

def process_image(image_path, unit_number):
    """呼叫 Claude API 辨識並分析單張圖片"""
    image_data = encode_image(image_path)
    ext = Path(image_path).suffix.lower()
    media_type = "image/jpeg" if ext in (".jpg", ".jpeg") else "image/png"

    prompt = """請仔細辨識這張圖片中的英文文章，並完成以下工作：

1. 完整轉錄圖片中的所有英文文字（包含標題、文章本文、任何問題或補充說明）。
2. 將每個段落翻譯成流暢、自然的中文。
3. 從文章中提取重要單字，需排除下列基本詞彙：
   a, an, the, is, are, was, were, be, been, being, have, has, had,
   do, does, did, will, would, can, could, shall, should, may, might, must,
   to, of, in, on, at, for, and, but, or, nor, not, so, yet,
   it, this, that, these, those, he, she, they, we, I, you,
   his, her, their, our, my, your, its, which, who, what, how,
   more, very, just, also, only, then, when, if, as, with, from, by, about, into
   （以及其他明顯的基礎詞彙）
4. 同一個單字只列一次（不重複）。

請以下列 JSON 格式回覆，不要加任何其他說明文字：

{
  "title": "文章標題",
  "original_text": "完整英文原文（以\\n區分段落）",
  "translation": "完整中文翻譯（以\\n區分段落）",
  "vocabulary": [
    {
      "word": "英文單字",
      "pos": "詞性縮寫，如 n. / v. / adj. / adv.",
      "phonetics": "KK音標，如 /ɪɡˈzæmpəl/",
      "meaning": "中文意思",
      "example_en": "從文章中取或自造的例句（英文）",
      "example_zh": "例句中文翻譯"
    }
  ]
}"""

    response = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4096,
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": media_type,
                            "data": image_data,
                        },
                    },
                    {"type": "text", "text": prompt},
                ],
            }
        ],
    )

    raw = response.content[0].text.strip()

    # 嘗試擷取 JSON 區塊
    json_match = re.search(r"\{.*\}", raw, re.DOTALL)
    if json_match:
        try:
            return json.loads(json_match.group())
        except json.JSONDecodeError:
            pass

    # JSON 解析失敗時回傳原始文字供除錯
    return {"raw_response": raw, "parse_error": True, "title": f"Unit {unit_number}"}


# ============================================================
# 生成 Word 講義
# ============================================================
def set_cell_bg(cell, hex_color):
    """設定表格儲存格背景色"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)

def create_docx(progress_data):
    doc = Document()

    # 頁面邊距
    for section in doc.sections:
        section.top_margin    = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    # 封面標題
    heading = doc.add_heading("Six-Way Paragraphs", 0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph("中英對照講義")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].font.size = Pt(16)
    doc.add_page_break()

    sorted_keys = sorted(progress_data["units"].keys(), key=lambda x: int(x))

    for unit_key in sorted_keys:
        unit = progress_data["units"][unit_key]

        if unit.get("parse_error"):
            doc.add_heading(f"Unit {unit_key}（辨識失敗，請手動補充）", level=1)
            doc.add_paragraph(unit.get("raw_response", ""))
            doc.add_page_break()
            continue

        # ── 標題 ──
        doc.add_heading(f"Unit {unit_key}：{unit.get('title', '')}", level=1)

        # ── 英文原文 ──
        doc.add_heading("▌ 英文原文", level=2)
        for para in unit.get("original_text", "").split("\n"):
            if para.strip():
                p = doc.add_paragraph(para.strip())
                p.paragraph_format.space_after = Pt(4)

        # ── 中文翻譯 ──
        doc.add_heading("▌ 中文翻譯", level=2)
        for para in unit.get("translation", "").split("\n"):
            if para.strip():
                p = doc.add_paragraph(para.strip())
                p.paragraph_format.space_after = Pt(4)
                run = p.runs[0] if p.runs else p.add_run("")
                run.font.color.rgb = RGBColor(0x1A, 0x5C, 0x8A)

        # ── 單字表 ──
        vocab_list = unit.get("vocabulary", [])
        if vocab_list:
            doc.add_heading("▌ 重要單字", level=2)
            table = doc.add_table(rows=1, cols=5)
            table.style = "Table Grid"

            headers = ["單字", "音標", "詞性", "中文意思", "例句"]
            bg_header = "2E75B6"
            for i, hdr in enumerate(headers):
                cell = table.rows[0].cells[i]
                set_cell_bg(cell, bg_header)
                run = cell.paragraphs[0].add_run(hdr)
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                run.font.size = Pt(10)

            for idx, vocab in enumerate(vocab_list):
                row = table.add_row().cells
                bg = "D9E2F3" if idx % 2 == 0 else "FFFFFF"
                values = [
                    vocab.get("word", ""),
                    vocab.get("phonetics", ""),
                    vocab.get("pos", ""),
                    vocab.get("meaning", ""),
                    vocab.get("example_en", "") + "\n" + vocab.get("example_zh", ""),
                ]
                for i, val in enumerate(values):
                    set_cell_bg(row[i], bg)
                    row[i].paragraphs[0].add_run(val).font.size = Pt(9)

        doc.add_page_break()

    doc.save(DOCX_OUTPUT)
    print(f"  ✅ Word 講義：{DOCX_OUTPUT}")


# ============================================================
# 生成 Anki 匯入檔
# ============================================================
def create_anki_file(all_vocabulary):
    seen = set()
    lines = []

    # Anki 匯入標頭
    lines.append("#separator:tab")
    lines.append("#html:true")
    lines.append("#notetype:Basic")
    lines.append("#deck:Six-Way Paragraphs")
    lines.append("#columns:Front\tBack\tTags")
    lines.append("")

    for vocab in all_vocabulary:
        word = vocab.get("word", "").strip()
        if not word or word.lower() in seen:
            continue
        seen.add(word.lower())

        # 正面：單字 + AwesomeTTS 音頻標籤 + 音標
        filename = re.sub(r"[^\w]", "_", word.lower()) + ".mp3"
        front = (
            f"<b style='font-size:20px'>{word}</b>&nbsp;"
            f"[sound:{filename}]<br>"
            f"<span style='color:gray'>{vocab.get('phonetics','')}</span>"
        )

        # 背面：詞性 + 中文意思 + 英文例句 + 中文例句
        back_parts = []
        if vocab.get("pos"):
            back_parts.append(f"<i style='color:#888'>{vocab['pos']}</i>")
        if vocab.get("meaning"):
            back_parts.append(f"<b>{vocab['meaning']}</b>")
        if vocab.get("example_en"):
            back_parts.append(f"<hr><i>{vocab['example_en']}</i>")
        if vocab.get("example_zh"):
            back_parts.append(f"<span style='color:#555'>{vocab['example_zh']}</span>")
        back = "<br>".join(back_parts)

        # 標籤
        unit_num = vocab.get("unit", "")
        tags = f"six-way unit{unit_num}"

        lines.append(f"{front}\t{back}\t{tags}")

    with open(ANKI_OUTPUT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    print(f"  ✅ Anki 單字卡：{ANKI_OUTPUT}")
    print(f"     共 {len(seen)} 個不重複單字")


# ============================================================
# 主程式
# ============================================================
def main():
    print("=" * 55)
    print("  Six-Way Paragraphs 自動化處理腳本")
    print("=" * 55)

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    progress = load_progress()
    images = get_sorted_images(IMAGE_FOLDER)

    total     = len(images)
    completed = len(progress["completed"])
    remaining = total - completed

    print(f"  📁 圖片資料夾：{IMAGE_FOLDER}")
    print(f"  📊 總計：{total} 張 | 已完成：{completed} | 待處理：{remaining}")
    print("=" * 55)

    if remaining == 0:
        print("\n✅ 所有圖片已處理完畢，直接生成輸出檔案...")
    else:
        for unit_num, filename in images:
            unit_key = str(unit_num)

            if unit_key in progress["completed"]:
                continue

            image_path = os.path.join(IMAGE_FOLDER, filename)
            print(f"\n[{unit_num:3d}/{total}] 處理：{filename}")

            retry = 0
            while retry < 3:
                try:
                    result = process_image(image_path, unit_num)

                    # 為每個單字標記所屬 Unit
                    for vocab in result.get("vocabulary", []):
                        vocab["unit"] = unit_num

                    progress["all_vocabulary"].extend(result.get("vocabulary", []))
                    progress["units"][unit_key] = result
                    progress["completed"].append(unit_key)
                    save_progress(progress)

                    vocab_count = len(result.get("vocabulary", []))
                    title = result.get("title", "（無標題）")
                    print(f"       ✅ {title}  |  單字：{vocab_count} 個")
                    break

                except Exception as e:
                    retry += 1
                    print(f"       ⚠️  第 {retry} 次失敗：{e}")
                    time.sleep(10 * retry)

            if retry == 3:
                print(f"       ❌ Unit {unit_num} 三次失敗，跳過")

            # 每張間隔 3 秒，避免 API 速率限制
            time.sleep(3)

    # ── 生成輸出檔案 ──
    print("\n" + "=" * 55)
    print("  📝 生成輸出檔案中...")
    create_docx(progress)
    create_anki_file(progress["all_vocabulary"])

    print("\n" + "=" * 55)
    print("  🎉 全部完成！")
    print(f"  📄 Word 講義  → {DOCX_OUTPUT}")
    print(f"  🃏 Anki 單字卡 → {ANKI_OUTPUT}")
    print("=" * 55)


if __name__ == "__main__":
    main()

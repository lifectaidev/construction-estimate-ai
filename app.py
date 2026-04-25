import streamlit as st
import openai
import json
import base64
import io
import re
from datetime import date
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

try:
    import fitz  # PyMuPDF
    HAS_FITZ = True
except ImportError:
    HAS_FITZ = False

# ── ページ設定 ──────────────────────────────────────────
st.set_page_config(
    page_title="AI 建設見積アシスタント",
    page_icon="🏗️",
    layout="wide",
)

# ── OpenAI クライアント ─────────────────────────────────
client = openai.OpenAI(api_key=st.secrets["OPENAI_API_KEY"])

# ── カスタム CSS ────────────────────────────────────────
st.markdown("""
<style>
  [data-testid="stAppViewContainer"] { background: #f7f6f3; }
  .main-header {
    background: #1a3a2a;
    color: #fff;
    padding: 1.4rem 2rem;
    border-radius: 12px;
    margin-bottom: 1.5rem;
  }
  .main-header h1 { font-size: 1.35rem; margin: 0; font-weight: 600; }
  .main-header p  { font-size: 0.82rem; margin: 0.3rem 0 0; opacity: 0.7; }
  .section-card {
    background: #fff;
    border: 1px solid #e5e3de;
    border-radius: 10px;
    padding: 1.2rem 1.4rem;
    margin-bottom: 1rem;
  }
  .section-title {
    font-size: 0.75rem;
    font-weight: 600;
    letter-spacing: 0.08em;
    color: #7a7870;
    text-transform: uppercase;
    margin-bottom: 0.8rem;
  }
  .metric-row { display: flex; gap: 12px; margin-bottom: 1rem; }
  .metric-box { flex: 1; background: #f0f7f4; border-radius: 8px; padding: 0.9rem 1rem; }
  .metric-box .label { font-size: 0.72rem; color: #5a7a6a; margin-bottom: 4px; }
  .metric-box .value { font-size: 1.35rem; font-weight: 600; color: #1a3a2a; }
  .ai-comment {
    background: #f0f7f4;
    border-left: 3px solid #1D9E75;
    padding: 0.85rem 1rem;
    border-radius: 0 8px 8px 0;
    font-size: 0.83rem;
    line-height: 1.7;
    color: #3a5a4a;
    margin-bottom: 1rem;
  }
  .master-preview {
    background: #f9f9f8;
    border: 1px solid #e5e3de;
    border-radius: 8px;
    padding: 0.7rem 1rem;
    font-size: 0.78rem;
    margin-top: 0.5rem;
  }
  .badge-mat   { background:#dbeafe; color:#1d4ed8; font-size:0.68rem; padding:2px 8px; border-radius:10px; }
  .badge-labor { background:#fef3c7; color:#92400e; font-size:0.68rem; padding:2px 8px; border-radius:10px; }
  .badge-equip { background:#ede9fe; color:#5b21b6; font-size:0.68rem; padding:2px 8px; border-radius:10px; }
  .stButton > button {
    background: #1a3a2a !important;
    color: #5DCAA5 !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
  }
  .stButton > button:hover { opacity: 0.85 !important; }
</style>
""", unsafe_allow_html=True)

# ── ヘッダー ────────────────────────────────────────────
st.markdown("""
<div class="main-header">
  <h1>🏗️ AI 建設見積アシスタント</h1>
  <p>単価マスターと図面をアップロードするだけ。GPT-4o が工事種別・数量を読み取り、見積書を自動生成します。</p>
</div>
""", unsafe_allow_html=True)


# ── 単価マスター読み込み ──────────────────────────────────
def load_unit_price_master(excel_file) -> dict:
    """
    Excelの各シートを工事種別として読み込む。
    列フォーマット: 工事項目 | 種別 | 単位 | 単価（円） | 備考
    「工事項目」列と「単価」列が見つからないシート（使い方シート等）は自動スキップ。
    戻り値: {シート名: [{"工事項目":..., "種別":..., "単位":..., "単価":..., "備考":...}]}
    """
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    master = {}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows_out = []
        header = None
        item_key = type_key = unit_key = price_key = note_key = None

        for row in ws.iter_rows(values_only=True):
            if all(c is None for c in row):
                continue

            if header is None:
                # 「項目」と「単価」を両方含む行をヘッダー行として採用
                # タイトル行など必須列がない行はスキップして次の行を探す
                candidate = [str(c).strip() if c is not None else "" for c in row]
                has_item  = any("項目" in c for c in candidate)
                has_price = any("単価" in c for c in candidate)
                if not has_item or not has_price:
                    continue  # タイトル行等はスキップ
                header    = candidate
                item_key  = next((k for k in header if "項目" in k), None)
                price_key = next((k for k in header if "単価" in k), None)
                type_key  = next((k for k in header if "種別" in k), None)
                unit_key  = next((k for k in header if "単位" in k), None)
                note_key  = next((k for k in header if "備考" in k), None)
                continue

            row_dict  = dict(zip(header, row))
            item_name = str(row_dict.get(item_key, "") or "").strip()
            if not item_name:
                continue

            try:
                price = int(float(row_dict.get(price_key, 0) or 0))
            except (ValueError, TypeError):
                price = 0

            rows_out.append({
                "工事項目": item_name,
                "種別":   str(row_dict.get(type_key, "") or "").strip() if type_key else "",
                "単位":   str(row_dict.get(unit_key, "") or "").strip() if unit_key else "",
                "単価":   price,
                "備考":   str(row_dict.get(note_key, "") or "").strip() if note_key else "",
            })

        if rows_out:
            master[sheet_name] = rows_out
    return master


# ── PDF → 画像変換 ──────────────────────────────────────
def pdf_to_images_b64(pdf_bytes: bytes) -> list[tuple[str, str]]:
    """PDFの各ページをPNG画像に変換してbase64リストを返す"""
    if not HAS_FITZ:
        return []
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    results = []
    for page in doc:
        pix = page.get_pixmap(dpi=150)
        img_bytes = pix.tobytes("png")
        b64 = base64.b64encode(img_bytes).decode()
        results.append((b64, "image/png"))
    doc.close()
    return results


# ── GPT-4o Vision 解析 ──────────────────────────────────
def analyze_drawing(uploaded_files: list, master_items: list, construction_type: str) -> dict:
    """図面・仕様書から工事数量を読み取る"""
    items_desc = "\n".join(
        f"  - {item['工事項目']}（単位: {item['単位']}）"
        for item in master_items
    )
    system_prompt = f"""あなたは建設積算の専門家AIです。
アップロードされた図面・仕様書を解析し、各工事項目の数量を抽出してください。

【工事種別】{construction_type}

【積算対象の工事項目一覧】
{items_desc}

以下のJSON形式のみで回答してください（余分なテキスト・マークダウン不要）:
{{
  "quantities": {{
    "<工事項目名>": {{"quantity": <数値>, "unit": "<単位>", "basis": "<算出根拠（例: 床面積120㎡×0.7）>"}}
  }},
  "confidence": "<解析信頼度: 高/中/低>",
  "summary": "<図面解析の要約（2〜3文）>",
  "notes": [<図面から読み取った特記事項のリスト>]
}}

工事項目名は上記一覧の表記と完全に一致させてください。
数量が読み取れない項目はquantitiesに含めないでください。"""

    content = []
    for f in uploaded_files:
        f.seek(0)
        file_bytes = f.read()
        suffix = f.name.lower().split(".")[-1]

        if suffix == "pdf":
            img_list = pdf_to_images_b64(file_bytes)
            if img_list:
                content.append({"type": "text", "text": f"[PDF: {f.name}]"})
                for b64, mime in img_list:
                    content.append({
                        "type": "image_url",
                        "image_url": {"url": f"data:{mime};base64,{b64}", "detail": "high"},
                    })
            else:
                content.append({"type": "text", "text": f"[PDF資料（画像変換不可）: {f.name}]"})
        else:
            mime = f"image/{suffix}" if suffix != "jpg" else "image/jpeg"
            b64 = base64.b64encode(file_bytes).decode()
            content.append({
                "type": "image_url",
                "image_url": {"url": f"data:{mime};base64,{b64}", "detail": "high"},
            })

    content.append({"type": "text", "text": "上記の図面・仕様書から各工事項目の数量を抽出してください。"})

    resp = client.chat.completions.create(
        model="gpt-4o",
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user",   "content": content},
        ],
        max_tokens=2000,
        temperature=0,
    )
    raw = (resp.choices[0].message.content or "").strip()
    if not raw:
        finish_reason = resp.choices[0].finish_reason
        raise ValueError(f"GPT-4oからの応答が空でした（finish_reason: {finish_reason}）。図面ファイルの形式または内容を確認してください。")

    raw = re.sub(r"^```json\s*", "", raw)
    raw = re.sub(r"\s*```$",    "", raw).strip()

    if not raw:
        raise ValueError("GPT-4oの応答からJSONを取り出せませんでした。")

    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        raise ValueError(f"JSONパースエラー: {e}\n--- GPT-4o応答 ---\n{raw[:500]}")


# ── 積算計算 ────────────────────────────────────────────
def build_estimate(master_items: list, quantities: dict, overhead_rate: float) -> tuple:
    rows = []
    total = 0

    for item in master_items:
        name = item["工事項目"]
        if name not in quantities:
            continue
        q_info  = quantities[name]
        qty     = float(q_info.get("quantity", 0))
        unit    = item["単位"] or q_info.get("unit", "")
        price   = item["単価"]
        amount  = round(qty * price)
        total  += amount
        rows.append({
            "項目": name,
            "種別": item["種別"],
            "数量": qty,
            "単位": unit,
            "単価": price,
            "金額": amount,
            "備考": item.get("備考", ""),
        })

    overhead = round(total * overhead_rate)
    rows.append({"項目": f"諸経費（{int(overhead_rate*100)}%）", "種別": "—",
                 "数量": "—", "単位": "—", "単価": "—", "金額": overhead, "備考": ""})
    subtotal   = total + overhead
    tax        = round(subtotal * 0.10)
    grand_total = subtotal + tax
    rows.append({"項目": "【小計（税別）】",    "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": subtotal,    "備考": ""})
    rows.append({"項目": "消費税（10%）",       "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": tax,         "備考": ""})
    rows.append({"項目": "【見積総額（税込）】", "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": grand_total, "備考": ""})
    return rows, subtotal, tax, grand_total


# ── Excel出力 ───────────────────────────────────────────
def create_excel(rows: list, company_name: str, project_name: str,
                 construction_type: str, today_str: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "見積書"

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 8
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 22

    dark        = "1a3a2a"
    green_light = "e8f5ef"
    gray_light  = "f5f5f3"

    # タイトル
    ws.merge_cells("A1:G1")
    ws["A1"] = "工　事　見　積　書"
    ws["A1"].font      = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill      = PatternFill("solid", start_color=dark)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    ws["A2"] = f"御見積先：{company_name}"
    ws["A2"].font = Font(size=11)
    ws.merge_cells("F2:G2")
    ws["F2"] = f"発行日：{today_str}"
    ws["F2"].alignment = Alignment(horizontal="right")
    ws["A3"] = f"工事名称：{project_name}"
    ws["A3"].font = Font(size=11)
    ws["A4"] = f"工事種別：{construction_type}"
    ws["A4"].font = Font(size=10, color="555555")
    for r in [2, 3, 4]:
        ws.row_dimensions[r].height = 18

    headers = ["項目", "種別", "数量", "単位", "単価（円）", "金額（円）", "備考"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=6, column=col, value=h)
        cell.font      = Font(bold=True, color="FFFFFF", size=10)
        cell.fill      = PatternFill("solid", start_color=dark)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 22

    thin   = Side(style="thin", color="cccccc")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    summary_labels = {"【小計（税別）】", "消費税（10%）", "【見積総額（税込）】"}
    for i, row in enumerate(rows):
        r       = i + 7
        is_total = row["項目"] == "【見積総額（税込）】"
        is_sum   = row["項目"] in summary_labels
        bg = dark if is_total else (green_light if is_sum else ("FFFFFF" if i % 2 == 0 else gray_light))
        fc = "FFFFFF" if is_total else "000000"

        vals = [row["項目"], row["種別"], row["数量"], row["単位"],
                row["単価"], row["金額"], row.get("備考", "")]
        for col, val in enumerate(vals, 1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.fill   = PatternFill("solid", start_color=bg)
            cell.font   = Font(bold=is_sum, color=fc, size=10)
            cell.border = border
            if col in (3, 5, 6) and isinstance(val, (int, float)):
                cell.number_format = "#,##0"
                cell.alignment     = Alignment(horizontal="right")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ════════════════════════════════════════════════════════
# UI レイアウト
# ════════════════════════════════════════════════════════
col_left, col_right = st.columns([1, 1.6], gap="large")

with col_left:

    # ── STEP 1: 単価マスター ──
    st.markdown('<div class="section-card"><div class="section-title">① 単価マスター（Excel）</div>', unsafe_allow_html=True)
    master_file = st.file_uploader(
        "単価マスター Excel をアップロード",
        type=["xlsx", "xls"],
        help="列フォーマット：工事項目 | 種別 | 単位 | 単価（円） | 備考　※シート名＝工事種別",
    )

    master = {}
    selected_type = None

    if master_file:
        try:
            master_file.seek(0)
            master = load_unit_price_master(master_file)
            if master:
                sheet_names = list(master.keys())
                selected_type = st.selectbox("工事種別（シート）を選択", sheet_names)
                items = master[selected_type]
                # プレビュー
                preview_html = (
                    '<div class="master-preview">'
                    f'<strong>{selected_type}</strong>　{len(items)} 項目読み込み済み<br>'
                    '<span style="color:#7a7870;">'
                    + "　".join(f"{it['工事項目']}（{it['単価']:,}円/{it['単位']}）" for it in items[:5])
                    + ("　…" if len(items) > 5 else "")
                    + "</span></div>"
                )
                st.markdown(preview_html, unsafe_allow_html=True)
            else:
                st.error("単価マスターを読み込めませんでした。列フォーマットを確認してください。")
        except Exception as e:
            st.error(f"Excel読み込みエラー: {e}")
    else:
        st.caption("Excel未アップロード。サンプルフォーマット：工事項目 | 種別 | 単位 | 単価（円） | 備考")

    st.markdown('</div>', unsafe_allow_html=True)

    # ── STEP 2: 図面・仕様書 ──
    st.markdown('<div class="section-card"><div class="section-title">② 図面・仕様書のアップロード</div>', unsafe_allow_html=True)
    uploaded_files = st.file_uploader(
        "PDF または 画像（PNG/JPG）",
        type=["pdf", "png", "jpg", "jpeg"],
        accept_multiple_files=True,
        help="基礎伏図・配筋図・仕様書など複数ファイル可",
    )
    if uploaded_files:
        st.caption(f"✅ {len(uploaded_files)} 件アップロード済み")
        if not HAS_FITZ:
            st.warning("PyMuPDF が未インストールのため PDF の画像変換はスキップされます（`pip install PyMuPDF`）")
    st.markdown('</div>', unsafe_allow_html=True)

    # ── STEP 3: 工事情報 ──
    st.markdown('<div class="section-card"><div class="section-title">③ 工事情報</div>', unsafe_allow_html=True)
    company_name  = st.text_input("御見積先（会社名）", value="〇〇建設株式会社")
    project_name  = st.text_input("工事名称",           value="△△邸 新築工事")
    overhead_rate = st.slider("諸経費率（%）", 5, 20, 10) / 100
    st.markdown('</div>', unsafe_allow_html=True)

    run_btn = st.button(
        "🤖  AI 積算を実行",
        use_container_width=True,
        disabled=(not master or not uploaded_files or selected_type is None),
    )
    if not master:
        st.caption("⬆ 単価マスターをアップロードしてください")
    elif not uploaded_files:
        st.caption("⬆ 図面・仕様書をアップロードしてください")

# ── STEP 4: AI実行＋結果表示 ──
with col_right:
    if run_btn and master and uploaded_files and selected_type:
        master_items = master[selected_type]

        # AI解析
        with st.spinner("GPT-4o が図面を解析中..."):
            try:
                ai_result  = analyze_drawing(uploaded_files, master_items, selected_type)
                quantities = ai_result.get("quantities", {})
                confidence = ai_result.get("confidence", "中")
                summary    = ai_result.get("summary", "")
                notes      = ai_result.get("notes", [])

                matched = [q for q in quantities if any(it["工事項目"] == q for it in master_items)]
                st.markdown(f"""
                <div class="ai-comment">
                <strong>📐 AI図面解析結果（信頼度：{confidence}）</strong><br>
                {summary}<br>
                <ul style="margin:0.5rem 0 0 1rem; padding:0;">
                  <li>工事種別：<strong>{selected_type}</strong></li>
                  <li>数量抽出項目数：<strong>{len(matched)} / {len(master_items)} 項目</strong></li>
                  {"".join(f"<li>{n}</li>" for n in notes)}
                </ul>
                </div>
                """, unsafe_allow_html=True)

            except Exception as e:
                st.error(f"図面解析エラー: {e}")
                quantities = {}
                confidence = "—"
                summary    = ""

        if not quantities:
            st.warning("数量を抽出できませんでした。図面を確認してください。")
            st.stop()

        # 積算
        with st.spinner("積算中..."):
            rows, subtotal, tax, grand_total = build_estimate(master_items, quantities, overhead_rate)

        # サマリー
        detail_rows = [r for r in rows if r["種別"] not in ("—",)]
        badge_map_label = {"材料": "材料費", "労務": "労務費", "機械": "機械経費"}
        cost_summary = {}
        for r in detail_rows:
            label = badge_map_label.get(r["種別"], r["種別"])
            cost_summary[label] = cost_summary.get(label, 0) + r["金額"]

        if cost_summary:
            metric_html = '<div class="metric-row">'
            for label, val in cost_summary.items():
                metric_html += f'<div class="metric-box"><div class="label">{label}</div><div class="value">¥{val:,}</div></div>'
            metric_html += "</div>"
            st.markdown(metric_html, unsafe_allow_html=True)

        st.markdown(f"""
        <div class="metric-row">
          <div class="metric-box" style="background:#1a3a2a;">
            <div class="label" style="color:#5DCAA5;">見積総額（税込）</div>
            <div class="value" style="color:#fff; font-size:1.7rem;">¥{grand_total:,}</div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        # 明細テーブル
        st.markdown('<div class="section-card"><div class="section-title">④ 積算明細</div>', unsafe_allow_html=True)

        badge_map = {"材料": "badge-mat", "労務": "badge-labor", "機械": "badge-equip"}

        def fmt_num(v):
            if isinstance(v, (int, float)):
                return f"{v:,.1f}" if isinstance(v, float) and v != int(v) else f"{int(v):,}"
            return str(v)

        table_html = """<table style="width:100%;border-collapse:collapse;font-size:0.8rem;">
        <thead><tr style="background:#1a3a2a;color:#fff;">
          <th style="padding:7px 8px;text-align:left;">項目</th>
          <th style="padding:7px 4px;text-align:center;">種別</th>
          <th style="padding:7px 4px;text-align:right;">数量</th>
          <th style="padding:7px 4px;text-align:left;">単位</th>
          <th style="padding:7px 4px;text-align:right;">単価</th>
          <th style="padding:7px 8px;text-align:right;">金額（円）</th>
        </tr></thead><tbody>"""

        summary_labels = {"【小計（税別）】", "消費税（10%）", "【見積総額（税込）】"}
        for i, row in enumerate(rows):
            is_total = row["項目"] == "【見積総額（税込）】"
            is_sum   = row["項目"] in summary_labels
            bg = "#1a3a2a" if is_total else ("#e8f5ef" if is_sum else ("#f9f9f8" if i % 2 == 0 else "#fff"))
            fc = "#fff" if is_total else "#000"
            fw = "600" if is_sum else "400"
            badge_cls  = badge_map.get(row["種別"], "")
            badge_html = f'<span class="{badge_cls}">{row["種別"]}</span>' if badge_cls else row["種別"]
            table_html += f"""<tr style="background:{bg};color:{fc};font-weight:{fw};">
              <td style="padding:6px 8px;border-bottom:1px solid #eee;">{row['項目']}</td>
              <td style="padding:6px 4px;text-align:center;border-bottom:1px solid #eee;">{badge_html}</td>
              <td style="padding:6px 4px;text-align:right;border-bottom:1px solid #eee;">{fmt_num(row['数量'])}</td>
              <td style="padding:6px 4px;border-bottom:1px solid #eee;">{row['単位']}</td>
              <td style="padding:6px 4px;text-align:right;border-bottom:1px solid #eee;">{fmt_num(row['単価'])}</td>
              <td style="padding:6px 8px;text-align:right;border-bottom:1px solid #eee;">{fmt_num(row['金額'])}</td>
            </tr>"""
        table_html += "</tbody></table>"
        st.markdown(table_html, unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        # Excel出力
        today_str   = date.today().strftime("%Y年%m月%d日")
        excel_bytes = create_excel(rows, company_name, project_name, selected_type, today_str)
        filename    = f"見積書_{project_name}_{date.today().strftime('%Y%m%d')}.xlsx"
        st.download_button(
            label="📥  見積書を Excel でダウンロード",
            data=excel_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

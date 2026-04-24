import streamlit as st
import openai
import json
import base64
import io
import re
from datetime import date
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── ページ設定 ──────────────────────────────────────────
st.set_page_config(
    page_title="基礎工事 AI 見積アシスタント",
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
  .metric-row {
    display: flex; gap: 12px; margin-bottom: 1rem;
  }
  .metric-box {
    flex: 1; background: #f0f7f4; border-radius: 8px;
    padding: 0.9rem 1rem;
  }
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
  <h1>🏗️ 基礎工事 AI 見積アシスタント</h1>
  <p>図面・資料をアップロードするだけ。GPT-4o が積算して見積書を自動生成します。</p>
</div>
""", unsafe_allow_html=True)

# ── 単価マスター（近畿・東海・関東 × 工事種別） ──────────
UNIT_PRICE_TABLE = {
    "近畿（奈良・大阪・京都）": {
        "べた基礎（一般住宅）":   {"根切": 2800, "砕石": 1500, "捨てコン": 2200, "型枠": 3500, "鉄筋_t": 165000, "コンクリ_m3": 12000, "養生": 800},
        "布基礎（木造軸組）":     {"根切": 2600, "砕石": 1400, "捨てコン": 2000, "型枠": 3200, "鉄筋_t": 160000, "コンクリ_m3": 11500, "養生": 750},
        "杭基礎（軟弱地盤）":     {"根切": 3200, "砕石": 1600, "捨てコン": 2400, "型枠": 3800, "鉄筋_t": 170000, "コンクリ_m3": 13000, "養生": 900},
        "独立基礎（鉄骨造）":     {"根切": 3000, "砕石": 1550, "捨てコン": 2300, "型枠": 3600, "鉄筋_t": 168000, "コンクリ_m3": 12500, "養生": 850},
    },
    "東海（愛知・岐阜・三重）": {
        "べた基礎（一般住宅）":   {"根切": 2900, "砕石": 1550, "捨てコン": 2300, "型枠": 3600, "鉄筋_t": 168000, "コンクリ_m3": 12500, "養生": 820},
        "布基礎（木造軸組）":     {"根切": 2700, "砕石": 1450, "捨てコン": 2100, "型枠": 3300, "鉄筋_t": 163000, "コンクリ_m3": 12000, "養生": 770},
        "杭基礎（軟弱地盤）":     {"根切": 3300, "砕石": 1650, "捨てコン": 2500, "型枠": 3900, "鉄筋_t": 173000, "コンクリ_m3": 13500, "養生": 920},
        "独立基礎（鉄骨造）":     {"根切": 3100, "砕石": 1600, "捨てコン": 2400, "型枠": 3700, "鉄筋_t": 171000, "コンクリ_m3": 13000, "養生": 870},
    },
    "関東（東京・神奈川・埼玉）": {
        "べた基礎（一般住宅）":   {"根切": 3200, "砕石": 1700, "捨てコン": 2500, "型枠": 4000, "鉄筋_t": 175000, "コンクリ_m3": 14000, "養生": 900},
        "布基礎（木造軸組）":     {"根切": 3000, "砕石": 1600, "捨てコン": 2300, "型枠": 3700, "鉄筋_t": 170000, "コンクリ_m3": 13500, "養生": 850},
        "杭基礎（軟弱地盤）":     {"根切": 3600, "砕石": 1800, "捨てコン": 2700, "型枠": 4300, "鉄筋_t": 180000, "コンクリ_m3": 15000, "養生": 1000},
        "独立基礎（鉄骨造）":     {"根切": 3400, "砕石": 1750, "捨てコン": 2600, "型枠": 4100, "鉄筋_t": 178000, "コンクリ_m3": 14500, "養生": 950},
    },
}

JIBAN_COST = {"なし": 0, "表層改良": 180000, "柱状改良": 450000, "鋼管杭": 780000}

# ── AI解析プロンプト ──────────────────────────────────────
SYSTEM_PROMPT = """あなたは建設積算の専門家AIです。
アップロードされた図面・資料（PDF/画像）を解析し、基礎工事の積算に必要な情報を抽出してください。

以下のJSON形式のみで回答してください（余分なテキスト・マークダウン不要）:
{
  "detected_area": <検出した延床面積（数値・㎡）。不明なら null>,
  "detected_foundation": <検出した基礎種別（文字列）。不明なら null>,
  "foundation_height": <基礎立上り高さ（mm）。不明なら 450>,
  "slab_thickness": <スラブ厚（mm）。不明なら 150>,
  "rebar_spec": <鉄筋仕様（例: "D13@200ダブル配筋"）。不明なら "D13@200シングル配筋">,
  "concrete_strength": <コンクリート強度（例: "Fc21"）。不明なら "Fc21">,
  "detected_notes": [<図面から読み取った特記事項のリスト>],
  "confidence": <解析信頼度: "高"/"中"/"低">,
  "summary": <図面解析の要約（2〜3文）>
}"""

# ── ユーティリティ ────────────────────────────────────────
def file_to_base64(uploaded_file) -> tuple[str, str]:
    data = uploaded_file.read()
    b64 = base64.b64encode(data).decode()
    suffix = uploaded_file.name.lower().split(".")[-1]
    mime = "application/pdf" if suffix == "pdf" else f"image/{suffix}"
    return b64, mime

def analyze_drawing(uploaded_files: list) -> dict:
    """GPT-4o Vision で図面を解析"""
    content = []
    for f in uploaded_files:
        b64, mime = file_to_base64(f)
        if mime == "application/pdf":
            content.append({"type": "text", "text": f"[PDF資料: {f.name}]"})
            content.append({
                "type": "image_url",
                "image_url": {"url": f"data:{mime};base64,{b64}", "detail": "high"}
            })
        else:
            content.append({
                "type": "image_url",
                "image_url": {"url": f"data:{mime};base64,{b64}", "detail": "high"}
            })
    content.append({"type": "text", "text": "上記の図面・資料から基礎工事の積算情報を抽出してください。"})

    resp = client.chat.completions.create(
        model="gpt-4o",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": content},
        ],
        max_tokens=1000,
        temperature=0,
    )
    raw = resp.choices[0].message.content.strip()
    raw = re.sub(r"^```json\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    return json.loads(raw)

def calc_quantities(area: float, foundation_type: str, foundation_height: int, slab_thickness: int) -> dict:
    """面積・基礎情報から数量を算出"""
    perimeter = (area ** 0.5) * 4
    kutteri_vol   = round(area * 0.7, 1)
    saiseki_area  = round(area * 1.0, 1)
    suteko_area   = round(area * 1.0, 1)
    kogatame_area = round(perimeter * (foundation_height / 1000) * 2, 1)
    rebar_ton     = round(area * 0.015, 2)
    concrete_m3   = round(area * (slab_thickness / 1000) + perimeter * (foundation_height / 1000) * 0.15, 1)
    yosei_area    = round(area * 1.0, 1)
    return {
        "根切": (kutteri_vol, "m³"),
        "砕石": (saiseki_area, "㎡"),
        "捨てコン": (suteko_area, "㎡"),
        "型枠": (kogatame_area, "m²"),
        "鉄筋": (rebar_ton, "t"),
        "コンクリ": (concrete_m3, "m³"),
        "養生": (yosei_area, "㎡"),
    }

def build_estimate(quantities: dict, unit_prices: dict, jiban_cost: int, overhead_rate: float = 0.10) -> list[dict]:
    """積算明細を生成"""
    rows = []
    key_map = {
        "根切":  ("根切り工事",         "労務", "根切"),
        "砕石":  ("砕石地業（t=100mm）", "材料", "砕石"),
        "捨てコン": ("捨てコンクリート",   "材料", "捨てコン"),
        "型枠":  ("型枠工事（基礎立上り）","労務", "型枠"),
        "鉄筋":  ("鉄筋工事",           "材料", "鉄筋_t"),
        "コンクリ": ("コンクリート打設",    "機械", "コンクリ_m3"),
        "養生":  ("養生・後処理",        "労務", "養生"),
    }
    total = 0
    for k, (name, badge, price_key) in key_map.items():
        qty, unit = quantities[k]
        price = unit_prices.get(price_key, 0)
        amount = round(qty * price)
        total += amount
        rows.append({"項目": name, "種別": badge, "数量": qty, "単位": unit, "単価": price, "金額": amount})

    if jiban_cost > 0:
        rows.append({"項目": "地盤改良工事", "種別": "機械", "数量": 1, "単位": "式", "単価": jiban_cost, "金額": jiban_cost})
        total += jiban_cost

    overhead = round(total * overhead_rate)
    rows.append({"項目": f"諸経費（{int(overhead_rate*100)}%）", "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": overhead})
    subtotal = total + overhead
    tax = round(subtotal * 0.10)
    grand_total = subtotal + tax
    rows.append({"項目": "【小計（税別）】", "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": subtotal})
    rows.append({"項目": "消費税（10%）",   "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": tax})
    rows.append({"項目": "【見積総額（税込）】", "種別": "—", "数量": "—", "単位": "—", "単価": "—", "金額": grand_total})
    return rows, subtotal, tax, grand_total

def create_excel(rows: list, company_name: str, project_name: str, today: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "見積書"

    # 列幅
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 8
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 16

    dark = "1a3a2a"
    green_light = "e8f5ef"
    gray_light = "f5f5f3"

    # タイトル行
    ws.merge_cells("A1:F1")
    ws["A1"] = "基　礎　工　事　見　積　書"
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", start_color=dark)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # 発行情報
    ws["A2"] = f"御見積先：{company_name}"
    ws["A2"].font = Font(size=11)
    ws["E2"] = f"発行日：{today}"
    ws["E2"].alignment = Alignment(horizontal="right")
    ws.merge_cells("E2:F2")
    ws["A3"] = f"工事名称：{project_name}"
    ws["A3"].font = Font(size=11)
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 20

    # ヘッダー行
    headers = ["項目", "種別", "数量", "単位", "単価（円）", "金額（円）"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", start_color=dark)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[5].height = 22

    thin = Side(style="thin", color="cccccc")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # データ行
    summary_labels = ["【小計（税別）】", "消費税（10%）", "【見積総額（税込）】"]
    for i, row in enumerate(rows):
        r = i + 6
        is_summary = row["項目"] in summary_labels
        bg = dark if row["項目"] == "【見積総額（税込）】" else (green_light if is_summary else ("FFFFFF" if i % 2 == 0 else gray_light))
        fc = "FFFFFF" if row["項目"] == "【見積総額（税込）】" else "000000"

        cells_data = [row["項目"], row["種別"], row["数量"], row["単位"], row["単価"], row["金額"]]
        for col, val in enumerate(cells_data, 1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.fill = PatternFill("solid", start_color=bg)
            cell.font = Font(bold=is_summary, color=fc, size=10)
            cell.border = border
            if col in (3, 5, 6) and isinstance(val, (int, float)):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ════════════════════════════════════════════════════════
# UI レイアウト
# ════════════════════════════════════════════════════════
col_left, col_right = st.columns([1, 1.6], gap="large")

with col_left:
    # ── STEP 1: アップロード ──
    st.markdown('<div class="section-card"><div class="section-title">① 図面・資料のアップロード</div>', unsafe_allow_html=True)
    uploaded_files = st.file_uploader(
        "PDF または 画像（PNG/JPG）",
        type=["pdf", "png", "jpg", "jpeg"],
        accept_multiple_files=True,
        help="基礎伏図・配筋図・地盤調査報告書など複数ファイル可",
    )
    if uploaded_files:
        st.caption(f"✅ {len(uploaded_files)} 件アップロード済み")
    st.markdown('</div>', unsafe_allow_html=True)

    # ── STEP 2: 工事条件 ──
    st.markdown('<div class="section-card"><div class="section-title">② 工事条件</div>', unsafe_allow_html=True)
    company_name  = st.text_input("御見積先（会社名）", value="〇〇建設株式会社")
    project_name  = st.text_input("工事名称",           value="△△邸 新築基礎工事")
    foundation_type = st.selectbox("工事種別", list(UNIT_PRICE_TABLE["近畿（奈良・大阪・京都）"].keys()))
    region          = st.selectbox("地域",    list(UNIT_PRICE_TABLE.keys()))
    area_input      = st.number_input("延床面積（㎡）", min_value=30.0, max_value=2000.0, value=120.0, step=5.0)
    jiban_type      = st.selectbox("地盤改良", list(JIBAN_COST.keys()))
    overhead_rate   = st.slider("諸経費率（%）", 5, 20, 10) / 100
    st.markdown('</div>', unsafe_allow_html=True)

    run_btn = st.button("🤖  AI 積算を実行", use_container_width=True)

# ── STEP 3 & 4: AI実行＋結果表示 ──
with col_right:
    if run_btn:
        unit_prices = UNIT_PRICE_TABLE[region][foundation_type]
        jiban_cost  = JIBAN_COST[jiban_type]

        # AI解析フェーズ
        if uploaded_files:
            with st.spinner("GPT-4o が図面を解析中..."):
                try:
                    # ファイルポインタをリセット
                    for f in uploaded_files:
                        f.seek(0)
                    ai_result = analyze_drawing(uploaded_files)
                    confidence = ai_result.get("confidence", "中")
                    detected_area = ai_result.get("detected_area")
                    foundation_height = ai_result.get("foundation_height", 450)
                    slab_thickness    = ai_result.get("slab_thickness", 150)
                    rebar_spec        = ai_result.get("rebar_spec", "D13@200シングル配筋")
                    notes             = ai_result.get("detected_notes", [])
                    summary           = ai_result.get("summary", "")

                    # 検出面積があれば優先
                    final_area = detected_area if detected_area else area_input

                    st.markdown(f"""
                    <div class="ai-comment">
                    <strong>📐 AI図面解析結果（信頼度：{confidence}）</strong><br>
                    {summary}<br>
                    <ul style="margin:0.5rem 0 0 1rem; padding:0;">
                      <li>検出面積：<strong>{final_area} ㎡</strong>{"（手動入力値を使用）" if not detected_area else "（図面から自動検出）"}</li>
                      <li>基礎立上り：<strong>{foundation_height} mm</strong></li>
                      <li>スラブ厚：<strong>{slab_thickness} mm</strong></li>
                      <li>鉄筋仕様：<strong>{rebar_spec}</strong></li>
                      {"".join(f"<li>{n}</li>" for n in notes)}
                    </ul>
                    </div>
                    """, unsafe_allow_html=True)

                except Exception as e:
                    st.warning(f"図面解析でエラーが発生しました。手動入力値で積算します。（{e}）")
                    final_area = area_input
                    foundation_height = 450
                    slab_thickness    = 150
        else:
            st.info("図面が未アップロードのため、手動入力値で積算します。")
            final_area = area_input
            foundation_height = 450
            slab_thickness    = 150

        # 数量算出
        with st.spinner("積算中..."):
            quantities = calc_quantities(final_area, foundation_type, foundation_height, slab_thickness)
            rows, subtotal, tax, grand_total = build_estimate(quantities, unit_prices, jiban_cost, overhead_rate)

        # サマリー
        mat_total   = sum(r["金額"] for r in rows if r["種別"] == "材料")
        labor_total = sum(r["金額"] for r in rows if r["種別"] == "労務")
        equip_total = sum(r["金額"] for r in rows if r["種別"] == "機械")

        st.markdown(f"""
        <div class="metric-row">
          <div class="metric-box"><div class="label">材料費</div><div class="value">¥{mat_total:,}</div></div>
          <div class="metric-box"><div class="label">労務費</div><div class="value">¥{labor_total:,}</div></div>
          <div class="metric-box"><div class="label">機械経費</div><div class="value">¥{equip_total:,}</div></div>
        </div>
        <div class="metric-row">
          <div class="metric-box" style="background:#1a3a2a;">
            <div class="label" style="color:#5DCAA5;">見積総額（税込）</div>
            <div class="value" style="color:#fff; font-size:1.7rem;">¥{grand_total:,}</div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        # 明細テーブル
        st.markdown('<div class="section-card"><div class="section-title">③ 積算明細</div>', unsafe_allow_html=True)

        badge_map = {"材料": "badge-mat", "労務": "badge-labor", "機械": "badge-equip"}

        def fmt_num(v):
            if isinstance(v, (int, float)):
                return f"{int(v):,}"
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
            badge_cls = badge_map.get(row["種別"], "")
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
        today_str = date.today().strftime("%Y年%m月%d日")
        excel_bytes = create_excel(rows, company_name, project_name, today_str)
        filename = f"見積書_{project_name}_{date.today().strftime('%Y%m%d')}.xlsx"
        st.download_button(
            label="📥  見積書を Excel でダウンロード",
            data=excel_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

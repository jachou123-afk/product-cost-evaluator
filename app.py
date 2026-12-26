# -*- coding: utf-8 -*-
"""採購成本評估工具 (Streamlit + Google Sheets)"""
import uuid
from datetime import date, datetime

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="採購成本評估", page_icon="📦", layout="wide")

CAI_DIVISOR = 28316
RECORD_SHEET = "評估紀錄"
SETTING_SHEET = "_設定"

HEADERS = [
    "紀錄ID", "貨號", "商品名稱", "選品日期", "備註", "商品連結",
    "長cm", "寬cm", "高cm", "毛重kg", "材數",
    "海運RMB", "海快RMB", "建議方式", "採用運費RMB",
    "規格", "單價RMB", "一箱數量", "整箱RMB", "運費覆蓋RMB",
    "成本pcs_RMB", "台幣成本", "預計售價", "毛利率",
    "匯率", "每材NT", "海運每kgNT", "海快RMB每kg",
    "建立時間", "更新時間",
    "中國境內運費RMB", "運送方式", "每組箱數",
]

FREIGHT_MODES = ("自動計算", "手動輸入")
SHIPPING = ("自動比價", "指定海運", "指定海快")

DEFAULT_SETTINGS = {"匯率": "4.5", "每材NT": "90", "海運每kgNT": "15", "海快RMB每kg": "8.5"}


# ---------------- Google Sheets ----------------
@st.cache_resource
def get_spreadsheet():
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    gc = gspread.authorize(creds)
    return gc.open_by_key(st.secrets["SHEET_ID"])


def get_ws(name: str, headers=None):
    ss = get_spreadsheet()
    try:
        ws = ss.worksheet(name)
    except gspread.WorksheetNotFound:
        ws = ss.add_worksheet(title=name, rows=2000, cols=len(headers or HEADERS) + 2)
        if headers:
            ws.append_row(headers)
    return ws


@st.cache_data(ttl=60)
def load_records() -> pd.DataFrame:
    ws = get_ws(RECORD_SHEET, HEADERS)
    values = ws.get_all_values()
    if len(values) <= 1:
        return pd.DataFrame(columns=HEADERS)
    # 加欄前的舊列可能省略尾端空值，補齊後再建立資料表。
    header = values[0]
    rows = [r + [""] * (len(header) - len(r)) for r in values[1:]]
    df = pd.DataFrame(rows, columns=header).fillna("")
    for c in HEADERS:
        if c not in df.columns:
            df[c] = ""
    df["每組箱數"] = df["每組箱數"].replace("", "1")
    return df[HEADERS]


@st.cache_data(ttl=300)
def load_settings() -> dict:
    ws = get_ws(SETTING_SHEET, ["項目", "數值"])
    values = ws.get_all_values()
    s = dict(DEFAULT_SETTINGS)
    for row in values[1:]:
        if len(row) >= 2 and row[0]:
            s[row[0]] = row[1]
    return s


def save_settings(s: dict):
    ws = get_ws(SETTING_SHEET, ["項目", "數值"])
    ws.clear()
    ws.append_row(["項目", "數值"])
    ws.append_rows([[k, str(v)] for k, v in s.items()])
    load_settings.clear()


def save_record_rows(rows: list, editing_id=None):
    ws = get_ws(RECORD_SHEET, HEADERS)
    # 支援原始 30 欄與已加境內運費、運送方式的 32 欄版本。
    header = ws.row_values(1)
    if header not in (HEADERS, HEADERS[:-1], HEADERS[:-3]):
        st.error("評估紀錄欄位與預期不同，請先核對表頭，尚未寫入。")
        st.stop()
    if len(header) < len(HEADERS):
        if ws.col_count < len(HEADERS):
            ws.add_cols(len(HEADERS) - ws.col_count)
        start = gspread.utils.rowcol_to_a1(1, len(header) + 1)
        ws.update(range_name=f"{start}:AG1", values=[HEADERS[len(header):]])
    # 編輯時只改同一筆紀錄，避免先清空整表。
    if editing_id:
        old = [i for i, key in enumerate(ws.col_values(1), 1) if key == editing_id]
        if not old:
            st.error("原紀錄已不存在，請重新整理歷史紀錄。")
            st.stop()
        ws.batch_update(
            [{"range": f"A{i}:AG{i}", "values": [row]} for i, row in zip(old, rows)],
            value_input_option="USER_ENTERED",
        )
        for i in reversed(old[len(rows):]):
            ws.delete_rows(i)
        rows = rows[len(old):]
    if rows:
        ws.append_rows(rows, value_input_option="USER_ENTERED")
    load_records.clear()


def delete_record(record_id: str):
    """刪除該紀錄ID的所有列（整表重寫，資料量中等以下沒問題）"""
    ws = get_ws(RECORD_SHEET, HEADERS)
    values = ws.get_all_values()
    if not values:
        return
    kept = [values[0]] + [r for r in values[1:] if (r[0] if r else "") != record_id]
    ws.clear()
    ws.update(values=kept, range_name="A1")
    load_records.clear()


# ---------------- 計算邏輯 ----------------
def fnum(x, default=0.0):
    try:
        return float(x)
    except (TypeError, ValueError):
        return default


def group_totals(L, W, H, kg, boxes):
    """同尺寸、同毛重的外箱合計，保留原始精度到最後計價。"""
    cm3 = L * W * H * boxes
    return kg * boxes, cm3 / 1_000_000, cm3 / CAI_DIVISOR


def calc_freight(L, W, H, kg, s, choice=SHIPPING[0], boxes=1):
    kg, cbm, cai = group_totals(L, W, H, kg, boxes)
    sea_vol_nt = cai * fnum(s["每材NT"])
    sea_wt_nt = kg * fnum(s["海運每kgNT"])
    sea_nt = max(sea_vol_nt, sea_wt_nt)
    rate = fnum(s["匯率"], 1) or 1
    sea_rmb = sea_nt / rate
    express_rmb = kg * fnum(s["海快RMB每kg"])
    if express_rmb > 0 and (sea_rmb == 0 or express_rmb < sea_rmb):
        method, best = "海快", express_rmb
    else:
        method, best = "海運", sea_rmb
    if choice == "指定海運":
        method, best = "海運", sea_rmb
    elif choice == "指定海快":
        method, best = "海快", express_rmb
    basis = "材積" if sea_vol_nt >= sea_wt_nt else "重量"
    # 多箱合計後才取到人民幣分，單箱沿用舊紀錄計價精度。
    if boxes > 1:
        best = round(best, 2)
    return dict(kg=kg, cbm=cbm, cai=cai, sea_vol_nt=sea_vol_nt, sea_wt_nt=sea_wt_nt,
                sea_rmb=sea_rmb, express_rmb=express_rmb,
                best=best, method=method, basis=basis)


def calc_costs(variants, domestic, freight, rate):
    """境內運費按總件數分攤，國際運費每規格採整組運費或手填總額，皆只計一次。"""
    total = sum(v["數量"] for v in variants)
    per_item = domestic / total if total else 0.0
    results = []
    for v in variants:
        qty = v["數量"]
        goods = v["單價"] * qty
        amount = v["運費覆蓋"] if v["手動"] else freight
        international = amount if qty else 0.0
        unit = v["單價"] + per_item + international / qty if qty else 0.0
        nt = unit * rate
        margin = 1 - nt / v["售價"] if v["售價"] and qty else None
        results.append((goods, international, unit, nt, margin))
    return results


def show_totals(boxes, kg, cbm, cai):
    st.markdown(
        f"**每組 {boxes} 箱**　·　總毛重 **{kg:,.2f} kg**"
        f"　·　總材積 **{cbm:,.6f} m³**（{cai:,.4f} 材）"
    )


def margin_label(m):
    if m is None:
        return "—"
    icon = "🟢" if m >= 0.45 else ("🟡" if m >= 0.30 else "🔴")
    return f"{icon} {m*100:.1f}%"


# ---------------- Session ----------------
def new_variant():
    return {"規格": "", "單價": 0.0, "數量": 0, "售價": 0, "手動": False, "運費覆蓋": 0.0}


def read_variant(row):
    # 舊資料的空白或 0 都代表自動計算，正數才是原本手填的分攤額。
    override = fnum(row["運費覆蓋RMB"])
    return {
        "規格": row["規格"], "單價": fnum(row["單價RMB"]),
        "數量": int(fnum(row["一箱數量"])), "售價": int(fnum(row["預計售價"])),
        "手動": override > 0, "運費覆蓋": override,
    }


def renew_inputs():
    # 編輯、複製與切換規格時，避免沿用舊輸入框的值。
    st.session_state.revision = st.session_state.get("revision", 0) + 1


def reset_form():
    renew_inputs()
    st.session_state.form = {
        "貨號": "", "商品名稱": "", "選品日期": date.today(),
        "備註": "", "商品連結": "", "境內": 0.0, "方式": SHIPPING[0],
        "長": 0.0, "寬": 0.0, "高": 0.0, "毛重": 0.0, "每組箱數": 1,
    }
    st.session_state.variants = [new_variant()]
    st.session_state.editing_id = None


def save_evaluation(settings):
    f = st.session_state.form
    variants = st.session_state.variants
    fr = calc_freight(f["長"], f["寬"], f["高"], f["毛重"], settings, f["方式"], f["每組箱數"])
    rate = fnum(settings["匯率"], 1) or 1
    total_qty = sum(v["數量"] for v in variants)
    costs = calc_costs(variants, f["境內"], fr["best"], rate)
    if not f["商品名稱"].strip():
        st.error("請先輸入商品名稱")
    elif any(v["手動"] and v["運費覆蓋"] <= 0 for v in variants):
        st.error("手動輸入的國際運費須大於 0，或請切回自動計算。")
    elif f["境內"] > 0 and not total_qty:
        st.error("有境內運費時，請先填數量以便分攤。")
    elif f["方式"] != SHIPPING[0] and not fr["best"] and any(
        v["數量"] and not v["手動"] for v in variants
    ):
        st.error("指定運送方式缺少計費資料，請補齊箱規、毛重或手動輸入國際運費。")
    else:
        rid = st.session_state.editing_id or uuid.uuid4().hex[:12]
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rows = []
        for v, (box_total, used_fr, cost_rmb, cost_nt, margin) in zip(variants, costs):
            rows.append([
                rid, f["貨號"], f["商品名稱"], str(f["選品日期"]), f["備註"], f["商品連結"],
                f["長"], f["寬"], f["高"], f["毛重"], round(fr["cai"], 4),
                round(fr["sea_rmb"], 2), round(fr["express_rmb"], 2), fr["method"], round(used_fr, 2),
                v["規格"], v["單價"], v["數量"], round(box_total, 2),
                v["運費覆蓋"] if v["手動"] else "",
                round(cost_rmb, 3), round(cost_nt, 2), v["售價"],
                round(margin, 4) if margin is not None else "",
                settings["匯率"], settings["每材NT"], settings["海運每kgNT"], settings["海快RMB每kg"],
                f.get("建立時間") or now, now, f["境內"], f["方式"], f["每組箱數"],
            ])
        save_record_rows(rows, st.session_state.editing_id)
        st.session_state.saved_message = f"已儲存「{f['商品名稱']}」，共 {len(rows)} 個規格"
        reset_form()


if "form" not in st.session_state:
    reset_form()

settings = load_settings()

# ---------------- Sidebar：費率設定 ----------------
with st.sidebar:
    st.header("⚙️ 費率設定")
    s_rate = st.text_input("匯率 NT/RMB", settings["匯率"])
    s_cai = st.text_input("海運 NT/材", settings["每材NT"])
    s_kg = st.text_input("海運 NT/kg", settings["海運每kgNT"])
    s_exp = st.text_input("海快 RMB/kg", settings["海快RMB每kg"])
    if st.button("儲存費率"):
        save_settings({"匯率": s_rate, "每材NT": s_cai, "海運每kgNT": s_kg, "海快RMB每kg": s_exp})
        st.success("已儲存，全公司共用此費率")
        st.rerun()
    settings = {"匯率": s_rate, "每材NT": s_cai, "海運每kgNT": s_kg, "海快RMB每kg": s_exp}
    st.caption("毛利率＝(售價−台幣成本)÷售價，未扣蝦皮手續費與廣告費。🟢≥45%｜🟡30–45%｜🔴<30%")

st.title("📦 採購成本評估")
tab_new, tab_history = st.tabs(["✏️ 新增評估", "🗂️ 歷史紀錄"])

# ================= 新增評估 =================
with tab_new:
    if "saved_message" in st.session_state:
        st.success(st.session_state.pop("saved_message"))
    f = st.session_state.form
    if st.session_state.editing_id:
        c1, c2 = st.columns([4, 1])
        c1.warning(f"正在編輯既有紀錄（ID: {st.session_state.editing_id[:8]}…），儲存時將覆蓋原紀錄")
        if c2.button("改為新增"):
            f.pop("建立時間", None)
            st.session_state.editing_id = None
            st.rerun()

    rev = st.session_state.get("revision", 0)
    st.subheader("① 商品資料")
    c = st.columns([1, 2, 1, 2])
    f["貨號"] = c[0].text_input("貨號", f["貨號"], placeholder="A093")
    f["商品名稱"] = c[1].text_input("商品名稱 *", f["商品名稱"], placeholder="新款硅藻土地墊")
    f["選品日期"] = c[2].date_input("選品日期", f["選品日期"])
    f["商品連結"] = c[3].text_input("商品連結（1688/蝦皮）", f["商品連結"])
    f["備註"] = st.text_input("備註", f["備註"], placeholder="關鍵字搜量、競品價格、供應商條件…")

    st.subheader("② 箱規與運費")
    st.caption("填單箱尺寸與含包材毛重。相同箱規可合併試算，例如一間儲物房分兩箱，每組箱數填 2，商品數量填 1。")
    c = st.columns(5)
    f["長"] = c[0].number_input("長 (cm)", min_value=0.0, value=float(f["長"]), step=1.0, key=f"field_{rev}_長")
    f["寬"] = c[1].number_input("寬 (cm)", min_value=0.0, value=float(f["寬"]), step=1.0, key=f"field_{rev}_寬")
    f["高"] = c[2].number_input("高 (cm)", min_value=0.0, value=float(f["高"]), step=1.0, key=f"field_{rev}_高")
    f["毛重"] = c[3].number_input("單箱毛重 (kg)", min_value=0.0, value=float(f["毛重"]), step=0.5, key=f"field_{rev}_毛重")

    f["每組箱數"] = c[4].number_input(
        "每組箱數", min_value=1, value=f.get("每組箱數", 1), step=1, key=f"boxes_{rev}",
        help="每組同尺寸、同毛重的紙箱數。只影響總毛重、材積和自動估算的國際運費。",
    )

    c = st.columns(2)
    f["境內"] = c[0].number_input(
        "中國境內運費（整筆 RMB）", min_value=0.0, value=f.get("境內", 0.0), step=1.0,
        key=f"domestic_{rev}", help="從供應商到集運倉的總運費，按各規格件數分攤。已含在單價或免運時填 0。",
    )
    f["方式"] = c[1].selectbox(
        "運送方式", SHIPPING, index=SHIPPING.index(f.get("方式", SHIPPING[0])),
        key=f"shipping_{rev}", help="自動比價採用海運與海快中較低的運費。指定方式時依該方式計算。",
    )
    fr = calc_freight(f["長"], f["寬"], f["高"], f["毛重"], settings, f["方式"], f["每組箱數"])
    rate = fnum(settings["匯率"], 1) or 1

    show_totals(f["每組箱數"], fr["kg"], fr["cbm"], fr["cai"])
    freight_df = pd.DataFrame([
        ["海運（材積）", f"材數 {fr['cai']:.3f} × {settings['每材NT']} NT/材", f"{fr['sea_vol_nt']:.2f}", f"{fr['sea_vol_nt']/rate:.2f}"],
        ["海運（重量）", f"{fr['kg']:g} kg × {settings['海運每kgNT']} NT/kg", f"{fr['sea_wt_nt']:.2f}", f"{fr['sea_wt_nt']/rate:.2f}"],
        ["海快（重量）", f"{fr['kg']:g} kg × {settings['海快RMB每kg']} RMB/kg", "—", f"{fr['express_rmb']:.2f}"],
    ], columns=["運送方式", "計算", "NT", "RMB"])
    st.dataframe(freight_df, hide_index=True)

    hint = f"（取{fr['basis']}）" if fr["method"] == "海運" else ""
    if fr["best"] > 0:
        st.info(f"**{f['方式']} · 採用{fr['method']}{hint}**　國際運費 **{fr['best']:.2f} RMB／組**"
                f"（NT${fr['best'] * rate:,.2f}）　中國境內運費另計")
    else:
        st.warning("請補齊箱規或毛重，尚無法估算所選方式的國際運費。")

    st.subheader("③ 規格成本試算")
    st.caption("自動計算會跟著第②區更新，每個規格計入一組國際運費。混裝時請選手動輸入，分別填入各規格分攤的總額。中國境內運費另按件數分攤。")
    outputs = []
    for i, v in enumerate(st.session_state.variants):
        c = st.columns([1.4, 1, 1, 1, 1.85, 1.15, 0.45])
        v["規格"] = c[0].text_input("規格名稱", v["規格"], key=f"vn{rev}_{i}", placeholder=f"規格 {i+1}")
        v["單價"] = c[1].number_input("單個價格 (RMB)", min_value=0.0, value=float(v["單價"]), step=0.1, key=f"vp{rev}_{i}")
        v["數量"] = c[2].number_input(
            "每組商品數量", min_value=0, value=int(v["數量"]), step=1, key=f"vq{rev}_{i}",
            help="這組外箱內可販售的商品總數。分裝多箱的單件商品填 1。",
        )
        v["售價"] = c[3].number_input("預計售價 (NT)", min_value=0, value=int(v["售價"]), step=1, key=f"vs{rev}_{i}")
        mode = c[4].radio(
            "國際運費", FREIGHT_MODES, horizontal=True, key=f"vm{rev}_{i}",
            index=int(v.get("手動", v["運費覆蓋"] > 0)),
        )
        if mode == "手動輸入" and not v.get("手動") and not v["運費覆蓋"]:
            v["運費覆蓋"] = round(fr["best"], 2)
        v["手動"] = mode == "手動輸入"
        if v["手動"]:
            v["運費覆蓋"] = c[5].number_input(
                "手動運費 (RMB)", min_value=0.0, value=float(v["運費覆蓋"]),
                step=1.0, key=f"vf{rev}_{i}", help="輸入這一列的國際運費總額，不再乘以箱數。",
            )
            if not v["運費覆蓋"]:
                c[5].warning("請填入大於 0 的金額")
        else:
            amount = f"¥{fr['best']:,.2f}" if fr["best"] else "待補箱規"
            c[5].metric("自動運費 (RMB)", amount)
        if len(st.session_state.variants) > 1 and c[6].button("移除", key=f"vd{rev}_{i}"):
            st.session_state.variants.pop(i)
            renew_inputs()
            st.rerun()

        outputs.append(st.empty())
        st.divider()

    variants = st.session_state.variants
    costs = calc_costs(variants, f["境內"], fr["best"], rate)
    total_qty = sum(v["數量"] for v in variants)
    missing_amount = any(v["手動"] and not v["運費覆蓋"] for v in variants)
    for out, v, (goods, intl, unit, nt, margin) in zip(outputs, variants, costs):
        if v["數量"] and not (v["手動"] and not v["運費覆蓋"]):
            share = f["境內"] * v["數量"] / total_qty
            source = "手動輸入" if v["手動"] else "自動計算"
            out.markdown(
                f"貨款 **¥{goods:,.2f}**　·　境內分攤 **¥{share:.2f}**　·　國際（{source}） **¥{intl:.2f}**"
                f"　·　每件 **¥{unit:.2f}／NT${nt:.2f}**　·　毛利率 **{margin_label(margin)}**"
            )
    if total_qty and not missing_amount:
        goods_sum = sum(c[0] for c in costs)
        intl_sum = sum(c[1] for v, c in zip(variants, costs) if v["數量"])
        total_nt = (goods_sum + f["境內"] + intl_sum) * rate
        st.markdown(f"**共 {total_qty} 件**　貨款 ¥{goods_sum:,.2f} ＋ 境內 ¥{f['境內']:,.2f} "
                    f"＋ 國際 ¥{intl_sum:,.2f}　｜　**到台合計 NT${total_nt:,.2f}**")

    if st.button("＋ 新增規格"):
        st.session_state.variants.append(new_variant())
        st.rerun()

    c1, c2 = st.columns([1, 4])
    c1.button("💾 儲存這筆評估", type="primary", on_click=save_evaluation, args=(settings,))
    c2.button("清空表單", on_click=reset_form)

# ================= 歷史紀錄 =================
with tab_history:
    df = load_records()
    c1, c2 = st.columns([4, 1])
    q = c1.text_input("🔍 搜尋", placeholder="貨號、商品名稱、規格、備註…", label_visibility="collapsed")
    if c2.button("🔄 重新整理"):
        load_records.clear()
        st.rerun()

    if df.empty:
        st.caption("還沒有任何評估紀錄。到「新增評估」建立第一筆吧。")
    else:
        if q.strip():
            ql = q.strip().lower()
            mask = (
                df["貨號"].str.lower().str.contains(ql, na=False, regex=False)
                | df["商品名稱"].str.lower().str.contains(ql, na=False, regex=False)
                | df["規格"].str.lower().str.contains(ql, na=False, regex=False)
                | df["備註"].str.lower().str.contains(ql, na=False, regex=False)
            )
            # 搜尋任一規格時帶出整筆，避免編輯時遺失其他規格或誤算分攤。
            df = df[df["紀錄ID"].isin(df.loc[mask, "紀錄ID"])]

        if df.empty:
            st.caption(f"找不到符合「{q}」的紀錄。")

        # 試算表的小時可能只有一位數，按實際建立時間排序，缺值留在最後。
        records = df.drop_duplicates("紀錄ID")
        order = records.sort_values(
            "建立時間",
            key=lambda times: pd.to_datetime(times, format="mixed", errors="coerce", utc=True),
            ascending=False,
            kind="stable",
            na_position="last",
        )["紀錄ID"].tolist()
        st.caption(f"共 {len(order)} 筆商品評估")

        for rid in order:
            g = df[df["紀錄ID"] == rid]
            first = g.iloc[0]
            margins = pd.to_numeric(g["毛利率"], errors="coerce").dropna()
            best_m = margins.max() if len(margins) else None
            sku = f"[{first['貨號']}] " if first["貨號"] else ""
            domestic = fnum(first["中國境內運費RMB"])
            choice = first["運送方式"] or SHIPPING[0]
            method = first["建議方式"]
            boxes = max(1, int(fnum(first["每組箱數"], 1)))
            intl = pd.to_numeric(g["採用運費RMB"], errors="coerce").fillna(0).sum()
            domestic_label = f"¥{domestic:,.2f}" if first["中國境內運費RMB"] != "" else "未另列"
            title = (
                f"{sku}{first['商品名稱']}　｜　{first['選品日期']}　｜　每組 {boxes} 箱 · {method} · 國際 ¥{intl:,.2f}"
                f" · 境內 {domestic_label}　｜　最高毛利 {margin_label(best_m)}"
            )

            with st.expander(title):
                st.caption(
                    f"單箱 {first['長cm']}×{first['寬cm']}×{first['高cm']} cm，毛重 {first['毛重kg']} kg"
                )
                weight, cbm, cai = group_totals(
                    *(fnum(first[k]) for k in ("長cm", "寬cm", "高cm", "毛重kg")), boxes
                )
                show_totals(boxes, weight, cbm, cai)
                st.caption(
                    f"每組試算　海運 ¥{first['海運RMB']} / 海快 ¥{first['海快RMB']}"
                    f"　·　匯率 {first['匯率']}　·　{choice}"
                )
                show = g[["規格", "單價RMB", "一箱數量", "整箱RMB", "成本pcs_RMB", "台幣成本", "預計售價", "毛利率"]].copy()
                qty = pd.to_numeric(g["一箱數量"], errors="coerce").fillna(0)
                show.insert(4, "境內分攤RMB", (domestic * qty / (qty.sum() or 1)).round(2))
                show.insert(5, "國際運費RMB", g["採用運費RMB"])
                show.insert(5, "計算方式", g["運費覆蓋RMB"].map(
                    lambda value: "手動輸入" if fnum(value) > 0 else "自動計算"
                ))
                show["毛利率"] = pd.to_numeric(show["毛利率"], errors="coerce").map(
                    lambda m: margin_label(m) if pd.notna(m) else "—"
                )
                show.rename(columns={"一箱數量": "每組商品數量", "整箱RMB": "每組貨款RMB"}, inplace=True)
                st.dataframe(show, hide_index=True)
                if first["備註"]:
                    st.caption(f"備註：{first['備註']}")
                if first["商品連結"]:
                    st.caption(f"連結：{first['商品連結']}")

                b1, b2, b3, _ = st.columns([1, 1.2, 1, 4])
                if b1.button("✏️ 編輯", key=f"e{rid}"):
                    st.session_state.form = {
                        "每組箱數": boxes, "境內": domestic, "方式": choice if choice in SHIPPING else SHIPPING[0],
                        "貨號": first["貨號"], "商品名稱": first["商品名稱"],
                        "建立時間": first["建立時間"],
                        "選品日期": pd.to_datetime(first["選品日期"]).date(),
                        "備註": first["備註"], "商品連結": first["商品連結"],
                        "長": fnum(first["長cm"]), "寬": fnum(first["寬cm"]),
                        "高": fnum(first["高cm"]), "毛重": fnum(first["毛重kg"]),
                    }
                    st.session_state.variants = [read_variant(r) for _, r in g.iterrows()]
                    st.session_state.editing_id = rid
                    renew_inputs()
                    st.rerun()
                if b2.button("📋 複製為新評估", key=f"c{rid}"):
                    st.session_state.form = {
                        "每組箱數": boxes, "境內": domestic, "方式": choice if choice in SHIPPING else SHIPPING[0],
                        "貨號": first["貨號"], "商品名稱": first["商品名稱"] + "（副本）",
                        "選品日期": date.today(),
                        "備註": first["備註"], "商品連結": first["商品連結"],
                        "長": fnum(first["長cm"]), "寬": fnum(first["寬cm"]),
                        "高": fnum(first["高cm"]), "毛重": fnum(first["毛重kg"]),
                    }
                    st.session_state.variants = [read_variant(r) for _, r in g.iterrows()]
                    st.session_state.editing_id = None
                    renew_inputs()
                    st.rerun()
                if b3.button("🗑️ 刪除", key=f"d{rid}"):
                    delete_record(rid)
                    st.success("已刪除")
                    st.rerun()

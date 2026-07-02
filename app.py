# -*- coding: utf-8 -*-
"""新品採購成本評估工具 (Streamlit + Google Sheets)"""
import uuid
from datetime import date, datetime

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="新品採購成本評估", page_icon="📦", layout="wide")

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
]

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
    df = pd.DataFrame(values[1:], columns=values[0])
    for c in HEADERS:
        if c not in df.columns:
            df[c] = ""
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


def append_record_rows(rows: list):
    ws = get_ws(RECORD_SHEET, HEADERS)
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


def calc_freight(L, W, H, kg, s):
    cai = (L * W * H) / CAI_DIVISOR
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
    basis = "材積" if sea_vol_nt >= sea_wt_nt else "重量"
    return dict(cai=cai, sea_vol_nt=sea_vol_nt, sea_wt_nt=sea_wt_nt,
                sea_rmb=sea_rmb, express_rmb=express_rmb,
                best=best, method=method, basis=basis)


def margin_label(m):
    if m is None:
        return "—"
    icon = "🟢" if m >= 0.45 else ("🟡" if m >= 0.30 else "🔴")
    return f"{icon} {m*100:.1f}%"


# ---------------- Session ----------------
def new_variant():
    return {"規格": "", "單價": 0.0, "數量": 0, "售價": 0, "運費覆蓋": 0.0}


def reset_form():
    st.session_state.form = {
        "貨號": "", "商品名稱": "", "選品日期": date.today(),
        "備註": "", "商品連結": "",
        "長": 0.0, "寬": 0.0, "高": 0.0, "毛重": 0.0,
    }
    st.session_state.variants = [new_variant()]
    st.session_state.editing_id = None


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
    if st.button("儲存費率", use_container_width=True):
        save_settings({"匯率": s_rate, "每材NT": s_cai, "海運每kgNT": s_kg, "海快RMB每kg": s_exp})
        st.success("已儲存，全公司共用此費率")
        st.rerun()
    settings = {"匯率": s_rate, "每材NT": s_cai, "海運每kgNT": s_kg, "海快RMB每kg": s_exp}
    st.caption("毛利率＝(售價−台幣成本)÷售價，未扣蝦皮手續費與廣告費。🟢≥45%｜🟡30–45%｜🔴<30%")

st.title("📦 新品採購成本評估")
tab_new, tab_history = st.tabs(["✏️ 新增評估", "🗂️ 歷史紀錄"])

# ================= 新增評估 =================
with tab_new:
    f = st.session_state.form
    if st.session_state.editing_id:
        c1, c2 = st.columns([4, 1])
        c1.warning(f"正在編輯既有紀錄（ID: {st.session_state.editing_id[:8]}…），儲存時將覆蓋原紀錄")
        if c2.button("改為新增"):
            st.session_state.editing_id = None
            st.rerun()

    st.subheader("① 商品資料")
    c = st.columns([1, 2, 1, 2])
    f["貨號"] = c[0].text_input("貨號", f["貨號"], placeholder="A093")
    f["商品名稱"] = c[1].text_input("商品名稱 *", f["商品名稱"], placeholder="新款硅藻土地墊")
    f["選品日期"] = c[2].date_input("選品日期", f["選品日期"])
    f["商品連結"] = c[3].text_input("商品連結（1688/蝦皮）", f["商品連結"])
    f["備註"] = st.text_input("備註", f["備註"], placeholder="關鍵字搜量、競品價格、供應商條件…")

    st.subheader("② 箱規與國際運費（單位：一箱）")
    c = st.columns(4)
    f["長"] = c[0].number_input("長 A (cm)", min_value=0.0, value=float(f["長"]), step=1.0)
    f["寬"] = c[1].number_input("寬 B (cm)", min_value=0.0, value=float(f["寬"]), step=1.0)
    f["高"] = c[2].number_input("高 (cm)", min_value=0.0, value=float(f["高"]), step=1.0)
    f["毛重"] = c[3].number_input("毛重 (kg)", min_value=0.0, value=float(f["毛重"]), step=0.5)

    fr = calc_freight(f["長"], f["寬"], f["高"], f["毛重"], settings)
    rate = fnum(settings["匯率"], 1) or 1

    freight_df = pd.DataFrame([
        ["海運（材積）", f"材數 {fr['cai']:.3f} × {settings['每材NT']} NT/材", f"{fr['sea_vol_nt']:.0f}", f"{fr['sea_vol_nt']/rate:.1f}"],
        ["海運（重量）", f"{f['毛重']} kg × {settings['海運每kgNT']} NT/kg", f"{fr['sea_wt_nt']:.0f}", f"{fr['sea_wt_nt']/rate:.1f}"],
        ["海快（重量）", f"{f['毛重']} kg × {settings['海快RMB每kg']} RMB/kg", "—", f"{fr['express_rmb']:.1f}"],
    ], columns=["運送方式", "計算", "NT", "RMB"])
    st.dataframe(freight_df, hide_index=True, use_container_width=True)

    hint = f"（取{fr['basis']}）" if fr["method"] == "海運" else ""
    st.info(f"**建議走 {fr['method']}{hint}**，一箱運費約 **{fr['best']:.1f} RMB**（海運取材積/重量較大者，再與海快比較取便宜）")

    st.subheader("③ 規格成本試算")
    for i, v in enumerate(st.session_state.variants):
        c = st.columns([1.5, 1, 1, 1, 1, 0.5])
        v["規格"] = c[0].text_input("規格名稱", v["規格"], key=f"vn{i}", placeholder=f"規格 {i+1}")
        v["單價"] = c[1].number_input("單個價格 (RMB)", min_value=0.0, value=float(v["單價"]), step=0.1, key=f"vp{i}")
        v["數量"] = c[2].number_input("一箱數量 (pcs)", min_value=0, value=int(v["數量"]), step=10, key=f"vq{i}")
        v["售價"] = c[3].number_input("預計售價 (NT)", min_value=0, value=int(v["售價"]), step=1, key=f"vs{i}")
        v["運費覆蓋"] = c[4].number_input("運費覆蓋 (RMB, 0=自動)", min_value=0.0, value=float(v["運費覆蓋"]), step=1.0, key=f"vf{i}")
        if len(st.session_state.variants) > 1 and c[5].button("🗑️", key=f"vd{i}"):
            st.session_state.variants.pop(i)
            st.rerun()

        box_total = v["單價"] * v["數量"]
        used_fr = v["運費覆蓋"] if v["運費覆蓋"] > 0 else fr["best"]
        if v["數量"] > 0:
            cost_rmb = (box_total + used_fr) / v["數量"]
            cost_nt = cost_rmb * rate
            margin = (v["售價"] - cost_nt) / v["售價"] if v["售價"] > 0 else None
            st.markdown(
                f"　整箱價格 **{box_total:,.1f} RMB**　·　成本/pcs **{cost_rmb:.2f} RMB**"
                f"　·　台幣成本 **{cost_nt:.2f} NT**　·　毛利率 **{margin_label(margin)}**"
            )
        st.divider()

    if st.button("＋ 新增規格"):
        st.session_state.variants.append(new_variant())
        st.rerun()

    c1, c2 = st.columns([1, 4])
    if c1.button("💾 儲存這筆評估", type="primary", use_container_width=True):
        if not f["商品名稱"].strip():
            st.error("請先輸入商品名稱")
        else:
            rid = st.session_state.editing_id or uuid.uuid4().hex[:12]
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            rows = []
            for v in st.session_state.variants:
                box_total = v["單價"] * v["數量"]
                used_fr = v["運費覆蓋"] if v["運費覆蓋"] > 0 else fr["best"]
                cost_rmb = (box_total + used_fr) / v["數量"] if v["數量"] else 0
                cost_nt = cost_rmb * rate
                margin = (v["售價"] - cost_nt) / v["售價"] if v["售價"] > 0 else ""
                rows.append([
                    rid, f["貨號"], f["商品名稱"], str(f["選品日期"]), f["備註"], f["商品連結"],
                    f["長"], f["寬"], f["高"], f["毛重"], round(fr["cai"], 4),
                    round(fr["sea_rmb"], 2), round(fr["express_rmb"], 2), fr["method"], round(used_fr, 2),
                    v["規格"], v["單價"], v["數量"], round(box_total, 2),
                    v["運費覆蓋"] if v["運費覆蓋"] > 0 else "",
                    round(cost_rmb, 3), round(cost_nt, 2), v["售價"],
                    round(margin, 4) if margin != "" else "",
                    settings["匯率"], settings["每材NT"], settings["海運每kgNT"], settings["海快RMB每kg"],
                    now, now,
                ])
            if st.session_state.editing_id:
                delete_record(rid)
            append_record_rows(rows)
            st.success(f"已儲存「{f['商品名稱']}」，共 {len(rows)} 個規格")
            reset_form()
            st.rerun()
    if c2.button("清空表單"):
        reset_form()
        st.rerun()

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
                df["貨號"].str.lower().str.contains(ql, na=False)
                | df["商品名稱"].str.lower().str.contains(ql, na=False)
                | df["規格"].str.lower().str.contains(ql, na=False)
                | df["備註"].str.lower().str.contains(ql, na=False)
            )
            df = df[mask]

        if df.empty:
            st.caption(f"找不到符合「{q}」的紀錄。")

        # 依紀錄ID分組，新的在上面
        order = df.drop_duplicates("紀錄ID").sort_values("建立時間", ascending=False)["紀錄ID"].tolist()
        st.caption(f"共 {len(order)} 筆商品評估")

        for rid in order:
            g = df[df["紀錄ID"] == rid]
            first = g.iloc[0]
            margins = pd.to_numeric(g["毛利率"], errors="coerce").dropna()
            best_m = margins.max() if len(margins) else None
            sku = f"[{first['貨號']}] " if first["貨號"] else ""
            title = f"{sku}{first['商品名稱']}　｜　{first['選品日期']}　｜　{first['建議方式']} {first['採用運費RMB']} RMB/箱　｜　最高毛利 {margin_label(best_m)}"

            with st.expander(title):
                st.caption(
                    f"箱規 {first['長cm']}×{first['寬cm']}×{first['高cm']} cm　·　{first['毛重kg']} kg"
                    f"　·　材數 {first['材數']}　·　海運 {first['海運RMB']} / 海快 {first['海快RMB']} RMB"
                    f"　·　匯率 {first['匯率']}"
                )
                show = g[["規格", "單價RMB", "一箱數量", "整箱RMB", "成本pcs_RMB", "台幣成本", "預計售價", "毛利率"]].copy()
                show["毛利率"] = pd.to_numeric(show["毛利率"], errors="coerce").map(
                    lambda m: margin_label(m) if pd.notna(m) else "—"
                )
                st.dataframe(show, hide_index=True, use_container_width=True)
                if first["備註"]:
                    st.caption(f"備註：{first['備註']}")
                if first["商品連結"]:
                    st.caption(f"連結：{first['商品連結']}")

                b1, b2, b3, _ = st.columns([1, 1.2, 1, 4])
                if b1.button("✏️ 編輯", key=f"e{rid}"):
                    st.session_state.form = {
                        "貨號": first["貨號"], "商品名稱": first["商品名稱"],
                        "選品日期": pd.to_datetime(first["選品日期"]).date(),
                        "備註": first["備註"], "商品連結": first["商品連結"],
                        "長": fnum(first["長cm"]), "寬": fnum(first["寬cm"]),
                        "高": fnum(first["高cm"]), "毛重": fnum(first["毛重kg"]),
                    }
                    st.session_state.variants = [
                        {"規格": r["規格"], "單價": fnum(r["單價RMB"]), "數量": int(fnum(r["一箱數量"])),
                         "售價": int(fnum(r["預計售價"])), "運費覆蓋": fnum(r["運費覆蓋RMB"])}
                        for _, r in g.iterrows()
                    ]
                    st.session_state.editing_id = rid
                    st.info("已載入到「新增評估」分頁，修改後儲存會覆蓋原紀錄")
                if b2.button("📋 複製為新評估", key=f"c{rid}"):
                    st.session_state.form = {
                        "貨號": first["貨號"], "商品名稱": first["商品名稱"] + "（副本）",
                        "選品日期": date.today(),
                        "備註": first["備註"], "商品連結": first["商品連結"],
                        "長": fnum(first["長cm"]), "寬": fnum(first["寬cm"]),
                        "高": fnum(first["高cm"]), "毛重": fnum(first["毛重kg"]),
                    }
                    st.session_state.variants = [
                        {"規格": r["規格"], "單價": fnum(r["單價RMB"]), "數量": int(fnum(r["一箱數量"])),
                         "售價": int(fnum(r["預計售價"])), "運費覆蓋": fnum(r["運費覆蓋RMB"])}
                        for _, r in g.iterrows()
                    ]
                    st.session_state.editing_id = None
                    st.info("已複製到「新增評估」分頁，儲存後會建立新紀錄")
                if b3.button("🗑️ 刪除", key=f"d{rid}"):
                    delete_record(rid)
                    st.success("已刪除")
                    st.rerun()

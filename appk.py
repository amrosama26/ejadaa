import streamlit as st
import pandas as pd
import joblib
import re
import unicodedata
from datetime import datetime
import numpy as np
import io
import plotly.graph_objects as go
from pathlib import Path
from openpyxl.styles import PatternFill
from plotly.subplots import make_subplots

# ===================== نظام الأشكال (الاختيار من القائمة الجانبية أو من تحت في الرئيسية) =====================
THEMES = {
    "إجادة — من اللوجو": dict(
        primary="#0B2A6B", secondary="#2F62C9", accent="#7F95C9", sky="#C3D2F0", violet="#6A5BC0",
        good="#14806A", warn="#C27A12", bad="#BF3B4A", gray="#94A1BF",
        bg="#F3F5FA", card="#FFFFFF", ink="#101B3B", muted="#5A6684", line="#E1E6F0", tint="#EDF2FB",
        radius="12px", hdr_bg="#FFFFFF", hdr_fg="#0B2A6B", hdr_line="#E1E6F0", btn="#0B2A6B", side="#0A2358"),
    "Power BI — مسطّح": dict(
        primary="#12239E", secondary="#118DFF", accent="#E66C37", sky="#A6D8FF", violet="#744EC2",
        good="#01B8AA", warn="#F2B600", bad="#D64550", gray="#A19F9D",
        bg="#F3F2F1", card="#FFFFFF", ink="#252423", muted="#605E5C", line="#E1DFDD", tint="#EFF6FC",
        radius="4px", hdr_bg="#FFFFFF", hdr_fg="#252423", hdr_line="#E1DFDD", btn="#0F6CBD", side="#252423"),
    "رسمي — كحلي": dict(
        primary="#0F2A4A", secondary="#2F6DB5", accent="#C8963E", sky="#9DBEE8", violet="#6B4FA0",
        good="#1E9E8A", warn="#D98E04", bad="#C0392B", gray="#9AA5B1",
        bg="#EEF1F5", card="#FFFFFF", ink="#1B2733", muted="#5B6B7B", line="#D9DFE7", tint="#EAF0F8",
        radius="6px", hdr_bg="#0F2A4A", hdr_fg="#FFFFFF", hdr_line="#0F2A4A", btn="#0F2A4A"),
    "محايد — رمادي": dict(
        primary="#1F2937", secondary="#4F46E5", accent="#0EA5E9", sky="#A5B4FC", violet="#7C3AED",
        good="#0D9488", warn="#D97706", bad="#DC2626", gray="#9CA3AF",
        bg="#F5F5F5", card="#FFFFFF", ink="#111827", muted="#6B7280", line="#E5E7EB", tint="#F3F4F6",
        radius="8px", hdr_bg="#FFFFFF", hdr_fg="#111827", hdr_line="#E5E7EB", btn="#4F46E5"),
    "زمردي — أخضر": dict(
        primary="#0B4A3B", secondary="#1F8A6D", accent="#7DAE9E", sky="#BFE0D4", violet="#6A6FB5",
        good="#2E7D32", warn="#C27A12", bad="#BF3B4A", gray="#93A39D",
        bg="#F2F7F5", card="#FFFFFF", ink="#12302A", muted="#546B64", line="#DCE7E3", tint="#E8F4F0",
        radius="12px", hdr_bg="#FFFFFF", hdr_fg="#0B4A3B", hdr_line="#DCE7E3", btn="#0F5F4B", side="#093D31"),
    "فيروزي — بحري": dict(
        primary="#0C4654", secondary="#16839B", accent="#7FAFBA", sky="#BCE1E8", violet="#5E6FB8",
        good="#1C8463", warn="#C27A12", bad="#C2414B", gray="#90A3A9",
        bg="#F1F7F9", card="#FFFFFF", ink="#10303A", muted="#516A73", line="#D9E6EA", tint="#E5F3F6",
        radius="14px", hdr_bg="#FFFFFF", hdr_fg="#0C4654", hdr_line="#D9E6EA", btn="#0E6377", side="#0A3A46"),
    "بنفسجي — هادي": dict(
        primary="#3A2470", secondary="#7650C8", accent="#A594CF", sky="#D9CDF3", violet="#3F7CC4",
        good="#1F8468", warn="#C27A12", bad="#C0394F", gray="#9D97AF",
        bg="#F7F5FB", card="#FFFFFF", ink="#251A42", muted="#645B7C", line="#E5E0EF", tint="#F1ECFA",
        radius="14px", hdr_bg="#FFFFFF", hdr_fg="#3A2470", hdr_line="#E5E0EF", btn="#5A37A8", side="#2F1D5E"),
    "نبيتي — كلاسيك": dict(
        primary="#5C1A33", secondary="#A3476A", accent="#C09AA8", sky="#EBCBD6", violet="#6B5FA8",
        good="#2B7F66", warn="#B9770E", bad="#D0342C", gray="#A89AA0",
        bg="#FAF6F7", card="#FFFFFF", ink="#34141F", muted="#745963", line="#EADFE3", tint="#F8ECF0",
        radius="8px", hdr_bg="#FFFFFF", hdr_fg="#5C1A33", hdr_line="#EADFE3", btn="#7A2445", side="#4B1429"),
    "رملي — دافي": dict(
        primary="#4A3520", secondary="#A8692A", accent="#C7A982", sky="#EBD5B8", violet="#7A6AA6",
        good="#4F7F3A", warn="#C98A0C", bad="#B83A2E", gray="#A89D90",
        bg="#F8F4EE", card="#FFFFFF", ink="#33261A", muted="#6E5F50", line="#E8DFD3", tint="#F7EEE2",
        radius="10px", hdr_bg="#FFFFFF", hdr_fg="#4A3520", hdr_line="#E8DFD3", btn="#7D4E1E", side="#3D2B1A"),
    "ليلي — كحلي": dict(
        dark=True, on="#0B1530",
        primary="#A9C1FA", secondary="#6F9BF5", accent="#7E93C8", sky="#3B5590", violet="#B09AF0",
        good="#4CC3A0", warn="#E8AE4A", bad="#F0808A", gray="#7F8CAE",
        bg="#0E1629", card="#17213A", ink="#E8EDF9", muted="#A3AFCC", line="#2A3757", tint="#20305A",
        radius="12px", hdr_bg="#17213A", hdr_fg="#E8EDF9", hdr_line="#2A3757", btn="#2F62C9", side="#0A1122"),
    "ليلي — رمادي": dict(
        dark=True, on="#0F1A18",
        primary="#8FE0CB", secondary="#45B79C", accent="#7FA69C", sky="#35665B", violet="#A8A0E8",
        good="#7CC96B", warn="#E5B04E", bad="#EE7F79", gray="#8A9190",
        bg="#161819", card="#1F2224", ink="#ECEEEE", muted="#A9B0AF", line="#33383A", tint="#24403A",
        radius="10px", hdr_bg="#1F2224", hdr_fg="#ECEEEE", hdr_line="#33383A", btn="#1F7F6A", side="#101213"),
}


def _theme_id(name):
    """رقم الشكل في الرابط، عشان الاختيار يفضل موجود بعد تحديث الصفحة"""
    return str(list(THEMES).index(name) + 1)


if "ui_theme" not in st.session_state:
    try:
        st.session_state["ui_theme"] = list(THEMES)[int(st.query_params.get("theme", "1")) - 1]
    except Exception:
        st.session_state["ui_theme"] = list(THEMES)[0]
_THEME_NAME = st.session_state.get("ui_theme", list(THEMES)[0])
if _THEME_NAME not in THEMES:
    _THEME_NAME = list(THEMES)[0]
_T = {"side": THEMES[_THEME_NAME]["primary"], "dark": False, "on": "#FFFFFF", **THEMES[_THEME_NAME]}

PRIMARY, SECONDARY, ACCENT = _T["primary"], _T["secondary"], _T["accent"]
SKY, VIOLET = _T["sky"], _T["violet"]
GOOD, WARN, BAD, GRAY = _T["good"], _T["warn"], _T["bad"], _T["gray"]
SUCCESS, WARNING, DANGER = GOOD, WARN, GRAY
BG, CARD = _T["bg"], _T["card"]
TEXT_DARK, TEXT_MUTED = _T["ink"], _T["muted"]
ON = _T["on"]   # لون الكلام المكتوب جوه الأعمدة
INK, MUTED, LINE = TEXT_DARK, TEXT_MUTED, _T["line"]
FONT = "'IBM Plex Sans Arabic', Tajawal, 'Segoe UI', Tahoma, sans-serif"

st.set_page_config(
    page_title="إجادة | لوحة متابعة التحصيل",
    page_icon="logo.png",
    layout="wide",
    initial_sidebar_state="expanded"
)


def _ver():
    try:
        return tuple(int(x) for x in st.__version__.split(".")[:2])
    except Exception:
        return (1, 0)


# Streamlit الجديد بيستخدم width="stretch" والقديم use_container_width
_W = {"width": "stretch"} if _ver() >= (1, 50) else {"use_container_width": True}
# زرار التحميل ما يعيدش تشغيل الصفحة (عشان النتيجة ما تختفيش بعد التحميل)
_DL = {"on_click": "ignore"} if _ver() >= (1, 43) else {}


def _base_theme():
    """ألوان Streamlit الأساسية (الجداول والحقول) من ألوان الشكل المختار"""
    want = {"theme.base": "dark" if _T["dark"] else "light", "theme.primaryColor": SECONDARY, "theme.backgroundColor": CARD,
            "theme.secondaryBackgroundColor": BG, "theme.textColor": INK}
    if _ver() >= (1, 50):
        want["theme.font"] = "IBM Plex Sans Arabic, Tajawal, Segoe UI, sans-serif"
    changed = False
    for k, v in want.items():
        try:
            if st.get_option(k) != v:
                st._config.set_option(k, v)
                changed = changed or st.get_option(k) == v
        except Exception:
            pass
    return changed


if _base_theme():
    st.rerun()
try:   # الشكل بيتكتب في الرابط
    if st.query_params.get("theme", "1") != _theme_id(_THEME_NAME):
        st.query_params["theme"] = _theme_id(_THEME_NAME)
except Exception:
    pass

_ROOT_VARS = (
    ":root{--primary:%(primary)s;--secondary:%(secondary)s;--accent:%(accent)s;--bg:%(bg)s;--card:%(card)s;"
    "--ink:%(ink)s;--muted:%(muted)s;--line:%(line)s;--tint:%(tint)s;--radius:%(radius)s;"
    "--good:%(good)s;--warn:%(warn)s;--bad:%(bad)s;--ctl:min(8px,%(radius)s);--line-2:color-mix(in srgb,%(line)s 60%%,%(gray)s);"
    "--hdr-bg:%(hdr_bg)s;--hdr-fg:%(hdr_fg)s;--hdr-line:%(hdr_line)s;--btn:%(btn)s;--side:%(side)s;--sh:0 1px 2px rgba(16,27,59,.05);}" % _T
)

_STATIC_CSS = """
/* ================= الأساس ================= */
html, body, .stApp, .stMarkdown, p, label, button, input, textarea, th, td, li, h1, h2, h3, h4, h5, bdi {
    font-family: 'IBM Plex Sans Arabic','Tajawal','Segoe UI',Tahoma,sans-serif !important;
}
.stApp{background:var(--bg);color:var(--ink);overflow-x:clip}
.block-container,[data-testid="stMainBlockContainer"]{max-width:1360px;padding:0 2rem 4rem;direction:rtl}
#MainMenu, footer, header{visibility:hidden}
/* Streamlit بيثبّت محاذاة النص على الشمال — هنا بترجع لليمين */
.block-container [data-testid="stMarkdownContainer"],.block-container [data-testid="stCaptionContainer"],
.block-container [data-testid="stHeading"],.block-container [data-testid="stHeadingWithActionElements"],
.block-container [data-testid="stHeadingWithActionElements"] *{text-align:right}
.block-container button [data-testid="stMarkdownContainer"]{text-align:center}
.js-plotly-plot,.plotly,[data-testid="stDataFrame"]{direction:ltr}
[data-testid="stSlider"]{direction:ltr}[data-testid="stSlider"] label{direction:rtl;width:100%}
[data-testid="stHeaderActionElements"]{display:none!important}
.stMarkdown p,.stMarkdown li{line-height:1.75}
bdi,.notes b,.summary b,.kpi b,.exp b{unicode-bidi:isolate}
hr{border:none!important;border-top:1px solid var(--line)!important;margin:.25rem 0!important}
[data-testid="stCaptionContainer"],[data-testid="stCaptionContainer"] p{color:var(--muted)!important;opacity:1;font-size:.875rem;line-height:1.7}
h1,h2,h3,h4,h5{color:var(--ink)!important;letter-spacing:0!important}
.stMarkdown h5{font-size:1.0625rem!important;font-weight:700!important;padding:1rem 0 0!important;margin:0!important}

[data-testid="stElementContainer"]:has(style),.element-container:has(style){display:none}
.block-container [data-testid="stMarkdownContainer"]{margin-bottom:0!important}
[data-testid="stMarkdownContainer"]>p:last-child{margin-bottom:0}

/* ================= الأزرار ================= */
.stButton button,.stDownloadButton button,.stPopover button{border-radius:var(--ctl)!important;min-height:2.6rem;padding:.4rem 1.1rem;
  border:1px solid var(--line-2);background:var(--card);color:var(--primary);box-shadow:none;transition:background .12s,border-color .12s}
.stButton button p,.stDownloadButton button p,.stPopover button p{font-weight:600;font-size:.9375rem}
.stButton button:hover,.stPopover button:hover{border-color:var(--primary);background:var(--tint);color:var(--primary)}
button[kind="primary"],button[data-testid="stBaseButton-primary"],.stDownloadButton button{
  background:var(--btn)!important;color:#fff!important;border:1px solid var(--btn)!important}
button[kind="primary"]:hover,button[data-testid="stBaseButton-primary"]:hover,.stDownloadButton button:hover{filter:brightness(1.22)}
button:focus-visible,[role="tab"]:focus-visible,summary:focus-visible{outline:2px solid var(--secondary)!important;outline-offset:2px}

/* ================= الحقول ================= */
[data-testid="stWidgetLabel"] p{font-size:.875rem;font-weight:500;color:var(--ink)}
[data-testid="stSelectbox"] [role="group"],[data-testid="stMultiSelect"] .react-aria-ComboBox>[role="group"],
div[data-baseweb="select"]>div,div[data-baseweb="input"],[data-testid="stTextInputRootElement"],[data-testid="stDateInputField"],[data-testid="stNumberInputContainer"]{
  background:var(--card)!important;border:1px solid var(--line-2)!important;border-radius:var(--ctl)!important}
[data-testid="stSelectbox"] [role="group"]:hover,[data-testid="stMultiSelect"] .react-aria-ComboBox>[role="group"]:hover{border-color:var(--secondary)!important}
[data-testid="stSelectbox"] input,[data-testid="stMultiSelect"] input{text-align:right;direction:rtl}
[data-testid="stMultiSelectTagsContainer"]>[role="group"]>span,span[data-baseweb="tag"]{
  background:var(--tint)!important;color:var(--primary)!important;border-radius:6px!important;font-weight:500}
[data-testid="stMultiSelectTagsContainer"] svg,span[data-baseweb="tag"] svg{fill:var(--primary)!important;color:var(--primary)!important}
[data-testid="stMultiSelectTagsContainer"]>[role="group"]>span button{padding:0 6px 0 0!important}
[data-testid="stSelectboxVirtualDropdown"],[data-testid="stMultiSelectDropdown"],[role="listbox"]{direction:rtl!important}
[role="option"]{text-align:right;direction:rtl;font-family:'IBM Plex Sans Arabic','Tajawal','Segoe UI',sans-serif}
[data-testid="stFileUploaderDropzone"]{background:var(--card);border:1.5px dashed var(--accent);border-radius:var(--ctl);min-height:64px}
[data-testid="stFileUploaderDropzone"]:hover{border-color:var(--primary);background:var(--tint)}

/* ================= التبويبات ================= */
[data-testid="stTabs"] [role="tablist"],div[data-baseweb="tab-list"]{gap:1.75rem;border-bottom:1px solid var(--line)}
[role="tab"]{padding:.7rem 0!important;color:var(--muted)}
[role="tab"] p{font-size:.9688rem!important;font-weight:500}
[role="tab"][aria-selected="true"]{color:var(--primary)!important}
[role="tab"][aria-selected="true"] p{font-weight:700}
[data-testid^="stTabsScroll"]{display:none!important} /* أسهم Streamlit بتغطي أول تبة في الاتجاه العربي؛ السحب شغال */
div[data-baseweb="tab-highlight"]{background:var(--primary)!important;height:3px!important}

/* ================= الجداول والتنبيهات ================= */
div[data-testid="stDataFrame"]{border-radius:var(--ctl);overflow:hidden;background:var(--card)}
div[data-testid="stAlert"],div[data-testid="stAlertContainer"]{border-radius:var(--ctl)}
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]){background:var(--tint);color:var(--ink)}
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]){background:color-mix(in srgb,var(--good) 13%,var(--card));color:color-mix(in srgb,var(--good) 45%,var(--ink))}
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]){background:color-mix(in srgb,var(--warn) 15%,var(--card));color:color-mix(in srgb,var(--warn) 40%,var(--ink))}
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]){background:color-mix(in srgb,var(--bad) 13%,var(--card));color:color-mix(in srgb,var(--bad) 50%,var(--ink))}
div[data-testid="stAlertContainer"] p{color:inherit}
div[data-testid="stExpander"] details{background:var(--card);border:1px solid var(--line)!important;border-radius:var(--ctl)}
div[data-testid="stExpander"] summary{color:var(--ink)}
div[data-testid="stExpander"] summary p{font-weight:600;font-size:.9063rem}

/* ================= الأقسام والكروت ================= */
.sec{display:flex;flex-wrap:wrap;align-items:baseline;gap:2px 12px;margin-top:1.1rem}
.sec-t{font-size:1.125rem;font-weight:700;color:var(--ink);line-height:1.5}
.sec .sub{color:var(--muted);font-size:.875rem}
.exp{color:var(--muted);font-size:.9063rem;line-height:1.8;max-width:100ch}
[class*="st-key-dcard"]{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:16px 20px 14px;gap:.4rem;box-shadow:var(--sh)}
[data-testid="stColumn"]>[data-testid="stVerticalBlock"]:has(>[data-testid="stLayoutWrapper"]>[class*="st-key-dcard"]){height:100%}
[data-testid="stLayoutWrapper"]:has(>[class*="st-key-dcard"]){flex:1 1 auto}
[data-testid="stLayoutWrapper"]>[class*="st-key-dcard"]{height:100%}
[class*="st-key-report_canvas"]{gap:1rem;padding-top:.25rem}
.rp-banner{display:flex;align-items:center;gap:18px;border-radius:var(--radius);padding:16px 22px;color:#fff}
.rp-banner img{width:60px;height:60px;object-fit:contain;background:#fff;border-radius:8px;padding:3px;flex-shrink:0}
.rp-t{font-size:1.4375rem;font-weight:700;line-height:1.4}
.rp-s{font-size:.9375rem;opacity:.88;line-height:1.6}
.rp-badge{margin-right:auto;font-size:1.25rem;font-weight:700;white-space:nowrap;font-variant-numeric:tabular-nums}
.notes{list-style:none;margin:0!important;padding:0!important;color:var(--ink)}
.notes li{margin:0!important;padding:8px 0;border-top:1px solid var(--line);line-height:1.8;font-size:.9375rem}
.notes li:first-child{border-top:none}

/* ================= الإجراءات المقترحة ================= */
.prio{display:flex;align-items:center;gap:9px;font-weight:700;font-size:1.125rem;color:var(--ink);margin:.9rem 0 .5rem}
.prio i{display:block;flex-shrink:0;width:11px;height:11px;border-radius:3px}
.ideas{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:0 20px}
.idea{display:grid;grid-template-columns:74px minmax(0,1fr) minmax(0,270px);gap:4px 18px;align-items:center;padding:13px 0;border-top:1px solid var(--line)}
.idea:first-child{border-top:none}
.idea .n{font-size:1.625rem;font-weight:700;color:var(--ink);font-variant-numeric:tabular-nums;line-height:1.3}
.idea .t{font-weight:700;color:var(--ink);font-size:1rem;line-height:1.6}
.idea .d{color:var(--muted);font-size:.875rem;line-height:1.7}
.idea .s{font-size:.8125rem;color:var(--muted);line-height:1.6}
.idea .s b{display:block;color:var(--ink);font-weight:600;font-size:.875rem}

/* ================= القائمة الجانبية (يمين) ================= */
[data-testid="stSidebar"]{background:var(--side)!important;border:none!important;direction:rtl}
[data-testid="stSidebarHeader"],[data-testid="stSidebarCollapseButton"],[data-testid="stSidebarResizeHandle"],
[data-testid="stSidebarCollapsedControl"],[data-testid="stExpandSidebarButton"]{display:none!important}
[data-testid="stSidebarContent"]{padding:0!important}
[data-testid="stSidebarUserContent"]{padding:18px 14px 20px!important;margin:0!important;width:100%;box-sizing:border-box}
[data-testid="stSidebar"] [data-testid="stVerticalBlock"]{gap:2px}
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"]{margin-bottom:0!important;text-align:right}
.sb-brand{display:flex;align-items:center;gap:11px;padding:0 4px 16px;margin-bottom:6px;border-bottom:1px solid rgba(255,255,255,.14)}
.sb-m{height:46px;width:auto;color:#fff;flex-shrink:0;display:block}
.sb-t{font-size:1rem;font-weight:700;color:#fff;line-height:1.45}
.sb-s{font-size:.78rem;color:rgba(255,255,255,.72);line-height:1.45}
.sb-g{font-size:.8rem;font-weight:500;color:rgba(255,255,255,.62);padding:14px 10px 5px}
[data-testid="stSidebar"] .stButton button{justify-content:flex-start;width:100%;background:transparent!important;border:none!important;
  min-height:2.3rem;padding:.3rem .65rem;border-radius:7px!important;color:rgba(255,255,255,.86)!important;filter:none!important}
[data-testid="stSidebar"] .stButton button>div{justify-content:flex-start;width:100%}
[data-testid="stSidebar"] .stButton button [data-testid="stIconMaterial"]{margin:0 0 0 8px}
[data-testid="stSidebar"] .stButton button p{font-weight:500;font-size:.92rem;text-align:right}
[data-testid="stSidebar"] .stButton button:hover{background:rgba(255,255,255,.09)!important;color:#fff!important}
[data-testid="stSidebar"] .stButton button[kind="primary"]{background:#fff!important;color:var(--side)!important}
[data-testid="stSidebar"] .stButton button[kind="primary"] p{font-weight:700}
[data-testid="stSidebar"] .stButton button:focus-visible{outline-color:#fff!important}
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p{color:rgba(255,255,255,.62);font-size:.8rem}
[data-testid="stSidebar"] .stSelectbox{margin-top:16px;padding-top:12px;border-top:1px solid rgba(255,255,255,.14)}
[data-testid="stSidebar"] [data-testid="stSelectbox"] [role="group"],[data-testid="stSidebar"] div[data-baseweb="select"]>div{
  background:rgba(255,255,255,.08)!important;border-color:rgba(255,255,255,.22)!important}
[data-testid="stSidebar"] [data-testid="stSelectbox"] input,[data-testid="stSidebar"] div[data-baseweb="select"] *{color:#fff!important;-webkit-text-fill-color:#fff}
[data-testid="stSidebar"] [data-testid="stSelectbox"] svg{color:#fff;fill:currentColor}
@media (min-width:901px){
  [data-testid="stAppViewContainer"]{flex-direction:row-reverse}
  [data-testid="stSidebar"]{width:244px!important;min-width:244px!important;max-width:244px!important;transform:none!important;margin:0!important;
    position:relative!important;left:auto!important;right:auto!important;visibility:visible!important}
  .st-key-topbar{display:none!important}
}
@media (max-width:900px){[data-testid="stSidebar"]{display:none!important}}

/* ================= رأس الصفحة ================= */
.pg{display:flex;flex-wrap:wrap;align-items:flex-end;justify-content:space-between;gap:4px 24px;padding:1.5rem 0 .2rem}
.pg-t{font-size:1.625rem;font-weight:700;color:var(--ink);line-height:1.35}
.pg-d{font-size:.9063rem;color:var(--muted);line-height:1.7;max-width:80ch}
.pg-x{font-size:.875rem;color:var(--muted);white-space:nowrap}
.st-key-topbar{background:var(--side);padding:10px 0;box-shadow:0 0 0 100vmax var(--side);clip-path:inset(0 -100vmax)}
.brand{display:flex;align-items:center;gap:12px}
.brand-t{font-size:1rem;font-weight:700;color:#fff;line-height:1.4}
.brand-s{font-size:.8125rem;color:rgba(255,255,255,.75);line-height:1.4}

/* ================= شريط الملف والفلاتر ================= */
[class*="st-key-ctrl_bar"]{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:14px 18px 16px;gap:.75rem;box-shadow:var(--sh)}
[class*="st-key-ctrl_bar"] [data-testid="stFileUploaderDropzone"]{min-height:46px;padding:4px 10px;background:var(--bg)}
[class*="st-key-ctrl_bar"] [data-testid="stFileUploader"] [data-testid="stWidgetLabel"]{display:none}
[class*="st-key-ctrl_bar"] .stPopover button{min-height:2.9rem}
[data-testid="stPopoverBody"]{direction:rtl;min-width:min(720px,92vw)}
[data-testid="stPopoverBody"] [data-testid="stMarkdownContainer"]{text-align:right;margin-bottom:0!important}
[data-testid="stPopoverBody"] [data-testid="stCaptionContainer"]{text-align:right}
.ctitle{font-weight:700;color:var(--ink);font-size:.9688rem;line-height:1.5}
.grp{font-weight:700;color:var(--ink);font-size:1.0625rem;margin:.5rem 0 -.25rem}
.chips{display:flex;flex-wrap:wrap;align-items:center;gap:2px 20px}
.chip{font-size:.8438rem;color:var(--muted)}
.chip b{color:var(--ink);font-weight:600;font-variant-numeric:tabular-nums}
.chip.good b{color:var(--good)}.chip.bad b{color:var(--bad)}
.empty{padding:26px 0 18px;color:var(--muted);font-size:.9375rem;line-height:1.8;text-align:center}
.empty b{display:block;color:var(--ink);font-size:1.125rem}

/* ================= المؤشرات ================= */
.kgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(176px,1fr));gap:14px}
.kgrid.k6{grid-template-columns:repeat(3,1fr)}
.kpi{position:relative;background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:15px 18px 14px;text-align:right;
  box-shadow:var(--sh);display:flex;flex-direction:column;overflow:hidden}
.kpi-h{display:flex;align-items:center;gap:9px;margin-bottom:5px}
.kpi-i{width:30px;height:30px;border-radius:8px;background:color-mix(in srgb,var(--c) 13%,var(--card));color:var(--c);display:grid;place-items:center;flex-shrink:0}
.kpi-i svg{width:17px;height:17px;display:block}
.kpi-l{font-size:.875rem;color:var(--muted);font-weight:500;line-height:1.4}
.kpi-v{font-size:1.875rem;font-weight:700;color:var(--ink);line-height:1.35;font-variant-numeric:tabular-nums;overflow-wrap:anywhere}
.kpi-v.txt{font-size:1.25rem;line-height:2}
.shrs{direction:rtl;padding-bottom:6px}
.shr{display:grid;grid-template-columns:minmax(130px,210px) 150px 1fr 52px;gap:14px;align-items:center;padding:9px 0;color:var(--ink);font-size:.95rem;text-align:right}
.shr-c{color:var(--muted);font-variant-numeric:tabular-nums}.shr-c b{color:var(--ink);font-size:1.05rem}
.shr-b{height:12px;border-radius:6px;background:var(--line);overflow:hidden}.shr-b i{display:block;height:100%;border-radius:6px}
.shr-p{font-weight:700;font-variant-numeric:tabular-nums;text-align:left}
.shr-h{color:var(--muted);font-size:.84rem;padding:4px 0 6px;border-bottom:1px solid var(--line)}.shr-h .shr-p{font-weight:400}
.trh{direction:rtl;text-align:right;color:var(--ink);margin:6px 0 8px}.trh b{display:block;font-size:1.2rem;line-height:1.7}.trh span{color:var(--muted);font-size:.95rem;line-height:1.8}
.shr-t{border-bottom:1px solid var(--line);padding-bottom:13px;margin-bottom:5px}.shr-t .shr-n{font-weight:700}
@media (max-width:640px){.shr{grid-template-columns:1fr auto 44px;gap:5px 10px}.shr-b{grid-column:1/-1;grid-row:2}.shr-h div:nth-child(3){display:none}}
@media (min-width:641px) and (max-width:1150px){.kpi-v{font-size:1.45rem}}
.kpi-s{font-size:.8125rem;color:var(--muted);line-height:1.6}
.kpi-s b{color:var(--ink);font-weight:700}
.kpi-b{height:5px;border-radius:3px;background:var(--line);margin-top:auto;overflow:hidden}
.kpi-b i{display:block;height:100%;background:var(--c);border-radius:3px}
.kpi-s+.kpi-b,.kpi-v+.kpi-b{transform:translateY(3px)}
.kpi-p{display:block;width:100%;height:34px;margin-top:auto;color:var(--c)}
div[data-testid="stMetric"]{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:15px 18px;box-shadow:var(--sh)}
div[data-testid="stMetricLabel"] p{color:var(--muted)!important;font-weight:500!important;font-size:.875rem}
div[data-testid="stMetricValue"],div[data-testid="stMetricValue"] *{color:var(--ink);font-weight:700;font-size:1.75rem;line-height:1.35;font-variant-numeric:tabular-nums}

/* ================= الخلاصة ================= */
.summary{display:grid;grid-template-columns:auto minmax(0,1fr);gap:8px 34px;align-items:center;background:var(--card);border:1px solid var(--line);
  border-radius:var(--radius);padding:20px 26px;box-shadow:var(--sh)}
.ring{width:168px;text-align:center}
.ring svg{width:148px;height:148px;display:block;margin:0 auto}
.ring div{font-size:.875rem;color:var(--muted);margin-top:4px}
.summary .st{font-weight:700;font-size:1.125rem;color:var(--ink);margin-bottom:2px}
.summary ul{list-style:none;margin:0;padding:0}
.summary li{margin:0;padding:7px 0;border-top:1px solid var(--line);line-height:1.75;font-size:.9375rem;color:var(--ink)}
.summary li:first-child{border-top:none}

/* ================= الرئيسية ================= */
.hero{position:relative;overflow:hidden;background:var(--side);color:#fff;border-radius:var(--radius);padding:34px 36px 32px;margin-top:1.5rem;min-height:176px}
.hero-t{font-size:2.125rem;font-weight:700;line-height:1.35;position:relative}
.hero-d{font-size:1rem;line-height:1.8;color:rgba(255,255,255,.82);position:relative;max-width:60ch}
.hero-x{margin-top:12px;position:relative}.hero-x .pg-x{color:rgba(255,255,255,.72);display:block}
.hero-m{position:absolute;left:5%;top:-34%;height:178%;width:auto;color:#fff;opacity:.13}
.rp-banner{position:relative;overflow:hidden}
.wm{position:absolute;left:32%;top:-75%;height:260%;width:auto;color:#fff;opacity:.08;pointer-events:none}
.home-g{display:flex;flex-wrap:wrap;align-items:baseline;gap:2px 12px;margin:.9rem 0 -.25rem}
.home-g b{font-size:1.125rem;font-weight:700;color:var(--ink)}
.home-g span{font-size:.875rem;color:var(--muted)}
[class*="st-key-home_"] [data-testid="stColumn"]>[data-testid="stVerticalBlock"]{height:100%}
[class*="st-key-home_"] [data-testid="stColumn"]>[data-testid="stVerticalBlock"]>[data-testid="stLayoutWrapper"]{flex:1 1 auto}
[class*="st-key-hcard"]{position:relative;gap:.7rem;height:100%;border-radius:var(--radius)}
[class*="st-key-hcard"]>[data-testid="stElementContainer"]{position:static}
[class*="st-key-hcard"]>[data-testid="stElementContainer"]:last-child{margin-top:auto}
[class*="st-key-hcard"] button::after{content:"";position:absolute;inset:0;z-index:1}
[class*="st-key-hcard_d"]{background:var(--card);border:1px solid var(--line);box-shadow:var(--sh);padding:0 20px 20px;overflow:hidden;transition:border-color .12s,box-shadow .12s}
[class*="st-key-hcard_d"]:hover{border-color:var(--secondary);box-shadow:0 6px 20px rgba(12,26,69,.10)}
.st-key-thm_bar{display:flex!important;flex-direction:row!important;flex-wrap:wrap!important;align-items:center;gap:14px!important;margin-top:28px;padding:14px 20px;background:var(--card);border:1px solid var(--line);border-radius:var(--radius)}
.st-key-thm_bar>div{width:auto!important;flex:0 0 auto!important;min-width:0!important}
.st-key-thm_bar>div:has(.thm-l){margin-left:auto}
.st-key-thm_bar [data-testid="stMarkdown"],.st-key-thm_bar .stButton,.st-key-thm_bar .stButton>div,.st-key-thm_bar .stTooltipHoverTarget{width:auto!important}
.thm-l{color:var(--muted);font-size:.95rem;white-space:nowrap}.thm-l b{color:var(--ink);margin-right:8px}
.st-key-thm_bar button{width:28px!important;height:28px!important;min-height:28px!important;min-width:28px!important;padding:0!important;border-radius:50%!important;border:0!important;transition:transform .12s}
.st-key-thm_bar button:hover{transform:scale(1.14)}
.st-key-thm_bar button:focus-visible{outline:2px solid var(--secondary);outline-offset:3px}
.st-key-thm_bar button p{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}
@media(max-width:640px){.st-key-thm_bar>div:has(.thm-l){flex-basis:100%!important}.st-key-thm_bar button{width:34px!important;height:34px!important;min-width:34px!important;min-height:34px!important}}
.hd-p{margin:0 -20px 16px;background:var(--tint);border-bottom:1px solid var(--line);height:138px;display:grid;place-items:center}
.hd-p svg{width:88%;height:112px;display:block}
.hd-t{font-size:1.25rem;font-weight:700;color:var(--ink);line-height:1.5}
.hd-d{font-size:.9063rem;color:var(--muted);line-height:1.8;margin-top:2px}
.hd-n{font-size:.8438rem;color:var(--muted);margin-top:8px}
.hd-n b{color:var(--ink);font-weight:600}
[class*="st-key-home_tools"]{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);box-shadow:var(--sh);overflow:hidden}
[class*="st-key-home_tools"] [data-testid="stHorizontalBlock"]{gap:0;align-items:stretch}
[class*="st-key-home_tools"] [data-testid="stColumn"]+[data-testid="stColumn"]{border-right:1px solid var(--line)}
[class*="st-key-hcard_t"]{padding:16px 18px 10px;border-radius:0;transition:background .12s}
[class*="st-key-hcard_t"]:hover{background:var(--tint)}
.ht-t{font-size:1rem;font-weight:700;color:var(--ink);line-height:1.6}
.ht-t{display:flex;align-items:center;gap:9px}
.ht-t i{width:30px;height:30px;border-radius:8px;background:var(--tint);color:var(--secondary);display:grid;place-items:center;flex-shrink:0}
.ht-t svg{width:17px;height:17px;display:block}
.ht-d{font-size:.8438rem;color:var(--muted);line-height:1.75;margin-top:2px}
[class*="st-key-hcard_t"] .stButton{text-align:right}
[class*="st-key-hcard_t"] .stButton button{background:none!important;border:none!important;padding:0;min-height:2rem;width:auto;color:var(--secondary)}
[class*="st-key-hcard_t"]:hover .stButton button p{text-decoration:underline;text-underline-offset:5px}

/* ================= صفحات الأدوات ================= */
[data-testid="stMain"] [data-testid="stFileUploader"]{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:14px 18px 16px;box-shadow:var(--sh)}
[class*="st-key-ctrl_bar"] [data-testid="stFileUploader"],[data-testid="stExpander"] [data-testid="stFileUploader"]{background:none!important;border:none!important;padding:0!important;box-shadow:none!important}
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"]{background:var(--bg)}
[data-testid="stMain"] .stDownloadButton button{width:auto!important;min-width:280px}
[data-testid="stMain"] .stButton button[kind="primary"]{width:auto!important;min-width:200px}
[data-testid="stMain"] [class*="st-key-hcard"] .stButton button[kind="primary"]{width:100%!important}
[data-testid="stMain"] [class*="_mode_"] .stButton button,[data-testid="stMain"] [class*="_mode_"].stButton button,[data-testid="stMain"] [class*="_mode_"] button{width:100%!important}
/* رسائل النجاح والمعلومات سطر هادي؛ التحذير والخطأ بس اللي في صندوق */
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]),div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]){background:none!important;padding:2px 0;border:none}
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) p::before{content:"";display:inline-block;width:9px;height:5px;border:solid var(--good);border-width:0 0 2px 2px;transform:rotate(-45deg) translate(1px,-3px);margin-left:9px}
div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) p{color:var(--muted);font-size:.9063rem}

@media (min-width:1100px){[class*="st-key-report_canvas"] .notes{columns:2;column-gap:40px}[class*="st-key-report_canvas"] .notes li{break-inside:avoid}}
@media (max-width:900px){.idea{grid-template-columns:56px minmax(0,1fr)}.idea .s{grid-column:2}}
@media (max-width:640px){
  .block-container,[data-testid="stMainBlockContainer"]{padding:0 1rem 3rem}
  .st-key-topbar [data-testid="stHorizontalBlock"]{gap:.5rem}
  .st-key-topbar [data-testid="stColumn"]{min-width:0!important;flex:1 1 40%!important}
  .st-key-topbar [data-testid="stColumn"]:first-child{flex-basis:100%!important}
  .hero{padding:22px 20px;margin-top:1rem;min-height:0}.hero-t{font-size:1.5rem}.hero-m{opacity:.09}
  [data-testid="stMain"] .stDownloadButton button,[data-testid="stMain"] .stButton button[kind="primary"]{width:100%!important;min-width:0}
  .pg{padding-top:1rem}.pg-t{font-size:1.4375rem}.pg-x{display:none}
  .kgrid,.kgrid.k6{grid-template-columns:1fr 1fr;gap:10px}.kpi{padding:12px 13px}.kpi-v{font-size:1.4rem}.kpi-i{display:none}
  .kpi:last-child:nth-child(odd){grid-column:1/-1}
  .summary{grid-template-columns:1fr;padding:18px}.ring{margin:0 auto}
  [class*="st-key-home_tools"] [data-testid="stColumn"]+[data-testid="stColumn"]{border-right:none;border-top:1px solid var(--line)}
  [class*="st-key-ctrl_bar"] [data-testid="stColumn"]:has(.stPopover){min-width:0!important;flex:1 1 45%!important}
  .rp-banner{flex-wrap:wrap;padding:14px 16px;gap:10px 14px}.rp-badge{margin-right:0}
  [data-testid="stTabs"] [role="tablist"]{gap:1.25rem}
  .idea{grid-template-columns:48px minmax(0,1fr);gap:4px 10px}.idea .n{font-size:1.3rem}.ideas{padding:0 14px}
}
@media (prefers-reduced-motion:reduce){*{transition:none!important;animation:none!important}}
"""

_THEME_CSS = ("<style>@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;500;600;700&display=swap');"
              + _ROOT_VARS + _STATIC_CSS + "</style>")
st.markdown(_THEME_CSS, unsafe_allow_html=True)

# ---------- ثيم الرسومات (Plotly) ----------
import plotly.io as pio
pio.templates["ejada"] = go.layout.Template(layout=dict(
    font=dict(family=FONT, color=TEXT_DARK, size=13),
    colorway=[SECONDARY, ACCENT, VIOLET, WARN, GOOD, BAD],
    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
    xaxis=dict(gridcolor=LINE, linecolor=GRAY, zeroline=False, ticks="outside", tickcolor=LINE),
    yaxis=dict(gridcolor=LINE, linecolor="rgba(0,0,0,0)", zeroline=False),
    title=dict(font=dict(size=15, color=TEXT_DARK), x=1, xanchor="right"),
    legend=dict(bgcolor="rgba(0,0,0,0)", borderwidth=0),
    hoverlabel=dict(font_family=FONT),
    margin=dict(l=40, r=20, t=50, b=40),
))
pio.templates.default = "plotly_white+ejada"


def clean_text(text):
    text = str(text)
    text = re.sub(r'\+?\d+', ' ', text)
    text = re.sub(r'[^\u0600-\u06FF\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def find_column(df, possible_names, keywords=None):
    for name in possible_names:
        if name in df.columns:
            return name
    if keywords:
        for c in df.columns:
            c_str = str(c).upper()
            if any(kw.upper() in c_str for kw in keywords):
                return c
    return None


def unify_result_columns(frame):
    """توحيد أعمدة النتيجة المترادفة (ناجحه / ناجحة / …) في عمود واحد"""
    frame = frame.copy()
    frame.columns = frame.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)

    def _key(name):
        s = str(name).strip().replace("ة", "ه").replace("ى", "ي")
        s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
        return " ".join(s.split()).lower()

    matched = []
    for c in frame.columns:
        if c == "__مصدر_الملف__":
            continue
        ck = _key(c)
        if ck in ("ناجحه", "ناجح", "نجاح", "success", "successful", "classification", "تصنيف", "نتيجه", "نتيجة") or "ناجح" in ck:
            matched.append(c)
    if len(matched) >= 1:
        series = frame[matched[0]]
        for c in matched[1:]:
            series = series.combine_first(frame[c])
        frame = frame.drop(columns=matched)
        frame["ناجحه"] = series
    return frame


@st.cache_resource
def load_models():
    model = joblib.load("model.pkl")
    vectorizer = joblib.load("vectorizer.pkl")
    return model, vectorizer


# ===================== الهيدر مع اللوجو =====================
# اللوجو مضمّن داخل الكود عشان يظهر دائمًا بدون الاعتماد على ملف خارجي
EJADA_LOGO_B64 = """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"""

def _cols(spec):
    try:
        return st.columns(spec, vertical_alignment="center")
    except TypeError:
        return st.columns(spec)


def _box(key):
    try:
        return st.container(key=key)
    except TypeError:
        return st.container(border=True)


def _ops_find_col(df, candidates):
    cols = list(df.columns)
    lower_map = {str(c).strip().lower(): c for c in cols}
    for cand in candidates:
        if cand in cols:
            return cand
        key = str(cand).strip().lower()
        if key in lower_map:
            return lower_map[key]
    for c in cols:
        cl = str(c).strip().lower()
        for cand in candidates:
            if str(cand).strip().lower() in cl or cl in str(cand).strip().lower():
                return c
    return None


def _ops_read_excel_raw(uploaded):
    if str(getattr(uploaded, "name", "")).lower().endswith(".csv"):
        try:
            df = pd.read_csv(uploaded, encoding="utf-8-sig")
        except UnicodeDecodeError:
            uploaded.seek(0)
            df = pd.read_csv(uploaded, encoding="cp1256")
        df = df.dropna(axis=1, how="all")
        df.columns = df.columns.astype(str).str.strip()
        return df, "csv"
    xl = pd.ExcelFile(uploaded)
    best, best_score = xl.sheet_names[0], -1
    for name in xl.sheet_names:
        try:
            tmp = pd.read_excel(xl, sheet_name=name, nrows=5)
            score = len([c for c in tmp.columns if not str(c).startswith("Unnamed")])
            if score > best_score:
                best, best_score = name, score
        except Exception:
            continue
    df = pd.read_excel(xl, sheet_name=best)
    df = df.dropna(axis=1, how="all")
    df.columns = df.columns.astype(str).str.strip()
    if len(df) > 0:
        first = df.iloc[0]
        emptyish = first.isna().all() or all(str(v).strip() in {"", "nan", "None"} for v in first.values)
        if emptyish:
            df = df.iloc[1:].reset_index(drop=True)
    return df, best


@st.cache_data(show_spinner=False)
def _ops_read_cached(file_bytes, name):
    f = io.BytesIO(file_bytes)
    f.name = name
    return _ops_read_excel_raw(f)


def _ops_read_excel(uploaded):
    df, sheet = _ops_read_cached(uploaded.getvalue(), uploaded.name)
    return apply_global_exclusion(df), sheet


def _ops_parse_date(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None
    ts = pd.to_datetime(v, errors="coerce", dayfirst=True)
    if pd.isna(ts):
        return None
    return ts.date()


def _ops_to_excel_download(df_dict, filename):
    import io as _io
    if not any(d is not None and len(d) for d in df_dict.values()):
        st.info("مفيش بيانات للتحميل")
        return
    buf = _io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet, d in df_dict.items():
            if d is not None and len(d):
                d.to_excel(writer, index=False, sheet_name=str(sheet)[:31])
    buf.seek(0)
    st.download_button(
        "تحميل النتيجة Excel",
        data=buf.getvalue(),
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        **_DL, **_W,
    )


# ============================================================================
#                  داشبورد النشاط + المحفظة (مدموجين في نفس الملف)
# ============================================================================
# ===================== المحافظ المستبعدة (افتراضيًا) =====================
EXCLUDE_DEFAULT_NAMES = [
    "Closed Payment All Insurance",
    "Archive II All Insurance",
    "PIM II Saico",
    "Missing Documents II Saico",
    "Hold II Saico",
    "Cancelled Recovery All Insurance",
]
# أنماط بتكشف نفس المحافظ حتى لو الاسم/الكود اتغير شوية (إنجليزي + عربي)
EXCLUDE_PATTERNS = [
    r"\barchive\b", r"\bpim\b", r"missing\s*doc", r"\bhold\b", r"\bclosed\b",
    r"cancel\w*\s+recov\w*", r"recov\w*\s+all\s+insur\w*",
    r"ارشيف", r"مستندات?\s*ناقص", r"هولد",
]
_EXCL_RE = [re.compile(p) for p in EXCLUDE_PATTERNS]

_AR_JUNK = re.compile(r"[\u0640\u064B-\u065F\u0670\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
_BAD_COLL = {
    "nan", "none", "null", "nat", "system", "admin", "administrator", "unassigned",
    "n/a", "na", "-", "--", "غير مسند", "بدون", "غير محدد", "لا يوجد",
    "closed", "close",
}


# ===================== أدوات نصية =====================
def norm_ar(v):
    """توحيد النص: شيل التشكيل والتطويل + توحيد الهمزات والتاء المربوطة + lowercase"""
    s = unicodedata.normalize("NFKC", str(v if v is not None else ""))
    s = _AR_JUNK.sub("", s)
    for a, b in (("ة", "ه"), ("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ى", "ي")):
        s = s.replace(a, b)
    return " ".join(s.split()).lower()


def _norm_en(v):
    return re.sub(r"[\s_\-]+", " ", norm_ar(v)).strip()


def matches_exclude(v, extra=()):
    t = _norm_en(v)
    if not t or t == "nan":
        return False
    if any(r.search(t) for r in _EXCL_RE):
        return True
    for x in extra:
        xx = _norm_en(x)
        if xx and xx in t:
            return True
    return False


def valid_collector(v):
    s = str(v).strip() if v is not None else ""
    if not s or s.lower() in _BAD_COLL:
        return False
    if re.fullmatch(r"[\d\s.\-_/]+", s):
        return False
    if not re.search(r"[A-Za-z\u0600-\u06FF]", s):
        return False
    if matches_exclude(s):
        return False
    return True


def short_name(v):
    s = str(v).strip()
    s = re.sub(r"^\s*[A-Za-z]+\s*\|\|\s*", "", s)  # بادئة الشركة مثل: Watanya ||
    return re.sub(r"\s*[-–—]\s*(?:سايكو|ولاء|saico|wala|waala)\s*$", "", s, flags=re.I).strip()


def norm_id(v):
    s = str(v).strip()
    if s.lower() in {"nan", "none", "", "nat"}:
        return ""
    return s[:-2] if s.endswith(".0") else s


def to_num(series):
    if series is None:
        return pd.Series(dtype=float)
    if series.dtype == object:
        series = series.astype(str).str.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,"))
        series = series.str.replace(",", "", regex=False).str.strip()
    return pd.to_numeric(series, errors="coerce")


def to_dt(series):
    """تحويل آمن لتاريخ (بيدعم نصوص ISO وdayfirst)"""
    if pd.api.types.is_datetime64_any_dtype(series):
        return series
    out = pd.to_datetime(series, errors="coerce")
    if out.isna().mean() > 0.3:
        try:
            alt = pd.to_datetime(series, errors="coerce", dayfirst=True, format="mixed")
            if alt.isna().mean() < out.isna().mean():
                out = alt
        except Exception:
            pass
    return out


def pick(df, cands, contains=None, exclude=None):
    """يلاقي عمود بالاسم (مطابقة تامة بعد التوحيد) أو بكلمة داخلية"""
    if df is None:
        return None
    cmap = {norm_ar(c): c for c in df.columns}
    for cand in cands:
        k = norm_ar(cand)
        if k in cmap:
            return cmap[k]
    for kw in (contains or []):
        k = norm_ar(kw)
        for nk, c in cmap.items():
            if k in nk and not any(norm_ar(e) in nk for e in (exclude or [])):
                return c
    return None


# ===================== قراءة الملفات =====================
@st.cache_data(show_spinner=False)
def load_table(file_bytes, name, keywords):
    """يقرأ أفضل شيت + يكتشف صف الهيدر. بيرجع (df, اسم الشيت)"""
    if str(name).lower().endswith(".csv"):
        for enc in ("utf-8-sig", "cp1256", "utf-8"):
            try:
                df = pd.read_csv(io.BytesIO(file_bytes), encoding=enc)
                break
            except Exception:
                df = None
        if df is None:
            raise ValueError("تعذر قراءة CSV")
        df = df.dropna(axis=1, how="all")
        df.columns = df.columns.astype(str).str.strip()
        return df, "csv"

    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    kws = [norm_ar(k) for k in keywords]
    best = (-1, xl.sheet_names[0], 0)
    for sh in xl.sheet_names:
        for hdr in range(0, 6):
            try:
                tmp = pd.read_excel(xl, sheet_name=sh, header=hdr, nrows=15)
            except Exception:
                continue
            cols = [norm_ar(c) for c in tmp.columns if not str(c).startswith("Unnamed")]
            hits = sum(1 for k in kws if any(k in c for c in cols))
            score = hits * 10 + len(cols)
            if score > best[0]:
                best = (score, sh, hdr)
    _, sh, hdr = best
    df = pd.read_excel(xl, sheet_name=sh, header=hdr)
    df = df.dropna(axis=1, how="all")
    df = df.loc[:, [not str(c).startswith("Unnamed") for c in df.columns]]
    df.columns = df.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    df = df.dropna(how="all").reset_index(drop=True)
    return df, sh


# ===================== الاستبعاد =====================
def portfolio_columns(df):
    return [c for c in df.columns if any(k in norm_ar(c) for k in ("portfolio", "محفظ"))]


def detect_excluded_values(df, port_cols):
    """القيم (المحافظ) اللي الأنماط بتكشفها كمستبعدة"""
    found = []
    for pc in port_cols:
        for v in df[pc].dropna().astype(str).unique():
            if matches_exclude(v) and v not in found:
                found.append(v)
    return found


def apply_exclusions(df, port_cols, coll_col, names_sel, extra_terms, require_collector):
    """
    بيرجع (df_kept, df_excluded, report)
    - يستبعد أي صف محفظته ضمن names_sel أو فيها كلمة من extra_terms
    - يستبعد أي صف اسم المحصل فيه هو نفسه كود محفظة مستبعدة
    - لو require_collector: يستبعد الصفوف اللي مفيهاش اسم محصل صالح
    """
    sel = {_norm_en(x) for x in names_sel}
    reason = pd.Series("", index=df.index, dtype=object)
    # صفوف (مسدد مسبقًا) بتفضل حتى لو من غير اسم محصل صالح (فاضي / system / Closed)
    _sub = pick(df, ["Sub State", "SubState", "الحالة الفرعية"], ["sub state", "substate", "الحاله الفرعيه"])
    keep_pb = df[_sub].map(is_paid_before) if _sub else pd.Series(False, index=df.index)

    for pc in port_cols:
        col = df[pc].astype(str)
        nrm = col.map(_norm_en)
        hit = nrm.isin(sel)
        if extra_terms:
            hit = hit | col.map(lambda s: any(_norm_en(x) and _norm_en(x) in _norm_en(s) for x in extra_terms))
        reason = reason.mask(hit & (reason == ""), "محفظة مستبعدة: " + col)

    if coll_col:
        ccol = df[coll_col].astype(str)
        nrm = ccol.map(_norm_en)
        as_code = nrm.isin(sel) | ccol.map(lambda s: matches_exclude(s, extra_terms))
        reason = reason.mask(as_code & (reason == ""), "كود محفظة في خانة المحصل: " + ccol)
        if require_collector:
            bad = ~ccol.map(valid_collector) & ~keep_pb
            reason = reason.mask(bad & (reason == ""), "بدون اسم محصل صالح (فاضي / system / Closed)")

    keep = reason == ""
    excluded = df[~keep].copy()
    excluded["سبب_الاستبعاد"] = reason[~keep]
    rep = (
        excluded["سبب_الاستبعاد"].value_counts().rename_axis("السبب").reset_index(name="عدد الصفوف")
        if len(excluded) else pd.DataFrame(columns=["السبب", "عدد الصفوف"])
    )
    if coll_col:
        _inv = ~df[coll_col].astype(str).map(valid_collector)
        rep.attrs["kept_paid_before"] = int((keep_pb & _inv & keep).sum())
    return df[keep].copy(), excluded, rep


# ===================== CSS + مكونات الواجهة =====================
_CARD_N = [0]


def inject_css():
    """التصميم كله في الثيم الرئيسي — الدالة دي بس بتصفّر عدّاد الكروت"""
    _CARD_N[0] = 0


def _rgba(hex_, a):
    h = hex_.lstrip("#")
    return f"rgba({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)},{a})"


# رمز إجادة كرسم متجه (نفس شكل اللوجو من غير النص) — لون واحد، بيفضل حاد في أي مقاس
_MARK_PATH = "M30.4 99.7C30.3 99.5 30.0 99.1 29.7 98.7C29.4 98.4 28.7 97.5 28.1 96.8C27.6 96.1 26.9 95.2 26.6 94.9C25.8 94.0 25.7 94.3 29.1 90.7C29.6 90.2 30.2 89.6 30.4 89.4C30.6 89.1 30.8 88.9 30.8 88.8C30.8 88.7 31.2 88.3 31.4 88.3C31.5 88.3 31.9 88.7 32.4 89.3C33.7 91.0 35.0 92.7 35.4 93.2C35.5 93.4 35.8 93.8 36.0 94.1C36.7 94.8 36.6 94.8 34.3 97.2C33.1 98.4 32.1 99.5 32.0 99.7C31.8 100.2 30.5 100.2 30.4 99.7ZM16.6 97.2C16.4 97.1 16.4 96.9 16.3 96.4C16.3 96.0 16.1 95.6 15.9 95.3C15.7 95.0 15.5 94.5 15.5 94.3C15.4 94.0 15.2 93.7 15.1 93.5C14.9 93.3 14.7 93.0 14.6 92.8C14.5 92.6 14.2 92.2 14.0 92.0C13.8 91.7 13.6 91.5 13.6 91.5C13.6 91.4 13.0 90.5 12.0 89.3C11.5 88.6 9.9 86.9 7.0 83.9C3.1 80.0 1.5 77.6 0.6 74.6C-0.6 70.5 0.1 67.5 3.0 64.3C4.0 63.1 4.1 63.1 5.2 61.9C6.3 60.7 7.0 60.9 6.3 62.3C5.8 63.3 5.7 65.5 6.1 66.9C6.2 67.3 6.4 67.9 6.4 68.3C6.5 68.7 6.6 69.2 6.8 69.4C6.9 69.6 7.1 70.2 7.3 70.6C8.3 72.6 9.7 74.6 12.1 76.9C14.8 79.7 17.4 82.5 18.5 83.9C18.9 84.4 19.4 85.0 19.6 85.2C19.8 85.4 20.0 85.8 20.2 86.1C20.3 86.3 20.5 86.6 20.6 86.7C20.8 86.9 20.9 87.2 21.0 87.6C21.1 87.9 21.3 88.2 21.4 88.3C21.7 88.5 21.9 89.1 21.9 89.6C21.9 90.2 22.2 90.6 22.5 90.4C23.6 89.8 23.9 86.6 23.1 84.4C22.9 84.0 22.8 83.5 22.7 83.2C22.7 82.9 22.5 82.4 22.4 82.2C22.2 82.0 22.0 81.6 21.9 81.4C21.8 81.1 21.6 80.7 21.4 80.4C21.2 80.2 21.1 79.9 21.1 79.8C21.1 79.8 20.9 79.5 20.6 79.1C20.4 78.8 20.0 78.2 19.7 77.9C17.9 75.4 17.1 74.5 14.0 71.4C12.4 69.8 12.0 69.3 12.0 69.0C12.0 68.6 17.2 63.5 17.7 63.5C18.0 63.5 18.5 63.9 20.3 65.8C23.1 68.6 23.3 68.8 23.6 69.2C23.7 69.4 24.4 70.3 25.1 71.3C26.8 73.5 27.1 74.0 27.3 74.5C27.4 74.8 27.7 75.2 27.8 75.4C28.0 75.6 28.2 76.1 28.3 76.5C28.4 76.9 28.7 77.5 28.9 77.9C29.4 79.0 29.3 82.6 28.8 83.7C28.6 84.0 28.4 84.5 28.3 84.8C28.3 85.1 28.0 85.5 27.8 85.8C27.6 86.1 27.2 86.5 27.0 86.7C26.8 87.0 26.5 87.4 26.4 87.6C26.0 88.2 24.0 90.3 22.1 92.2C21.7 92.6 20.8 93.5 20.2 94.2C19.5 94.9 18.9 95.5 18.7 95.6C18.6 95.7 18.2 96.1 17.9 96.5C17.2 97.3 16.9 97.5 16.6 97.2ZM47.1 95.8C46.7 95.7 45.9 95.6 45.4 95.6C44.8 95.5 44.4 95.4 44.1 95.2C43.9 95.0 43.4 94.8 43.1 94.7C42.5 94.4 40.3 92.3 39.7 91.5C39.1 90.8 38.4 89.9 37.9 89.3C37.5 88.8 37.2 88.2 37.4 88.1C37.5 88.0 38.5 88.3 39.2 88.7C39.7 88.9 40.1 89.1 40.4 89.1C40.7 89.1 41.5 89.1 42.2 89.2C43.3 89.4 43.6 89.4 44.8 89.2C45.5 89.1 46.3 89.0 46.7 89.0C47.2 89.0 47.4 88.9 47.7 88.6C48.0 88.4 48.3 88.3 48.7 88.2C49.0 88.2 49.3 88.0 49.5 87.8C49.7 87.7 50.1 87.4 50.4 87.3C51.5 86.8 53.0 85.6 53.3 85.0C53.4 84.8 53.7 84.6 53.9 84.5C54.2 84.4 54.6 84.0 55.2 83.2C55.7 82.5 56.3 81.8 56.5 81.6C56.7 81.4 56.9 81.0 57.0 80.8C57.1 80.5 57.3 80.2 57.5 80.0C57.7 79.8 57.9 79.4 58.0 79.2C58.2 78.9 58.3 78.7 58.4 78.6C58.5 78.6 58.6 78.3 58.8 78.0C58.9 77.7 59.1 77.4 59.3 77.2C59.5 77.0 59.7 76.7 59.7 76.6C59.8 76.3 60.2 75.5 60.8 74.5C61.3 73.7 61.3 73.2 60.7 73.2C60.4 73.2 58.9 74.1 57.2 75.4C56.5 76.0 54.5 78.0 54.4 78.3C54.3 78.4 54.2 78.7 54.1 78.8C53.5 79.7 53.0 81.3 52.9 82.7C52.8 84.5 52.5 84.4 51.2 82.5C50.4 81.4 49.9 80.6 49.4 80.1C49.2 79.9 49.0 79.4 48.9 79.1C48.8 78.8 48.5 78.3 48.4 78.0C47.9 77.3 47.9 74.8 48.4 74.0C48.5 73.7 48.7 73.2 48.8 72.8C48.9 72.5 49.2 72.1 49.3 71.9C49.5 71.7 49.9 71.1 50.3 70.6C51.2 69.6 53.0 68.1 53.9 67.6C54.1 67.5 54.6 67.2 55.0 66.9C55.4 66.6 56.6 66.0 57.7 65.4C60.1 64.3 60.2 64.2 61.0 63.8C61.6 63.4 62.0 63.2 63.6 62.1C63.9 61.9 64.1 61.7 64.1 61.7C64.1 61.6 64.3 61.5 64.5 61.4C64.7 61.3 64.9 61.0 65.0 60.8C65.1 60.6 65.3 60.4 65.5 60.4C65.8 60.3 65.8 60.3 66.6 61.4C66.8 61.7 67.2 62.1 67.3 62.3C67.5 62.5 67.8 62.9 68.0 63.2C68.4 63.8 68.9 64.5 69.7 65.5C70.0 65.9 70.3 66.3 70.4 66.5C70.8 67.0 70.8 67.3 70.4 68.6C70.2 69.2 70.0 70.1 69.9 70.5C69.6 71.6 69.0 73.3 68.9 73.7C68.8 73.9 68.6 74.3 68.6 74.6C68.5 74.9 68.3 75.3 68.2 75.6C68.0 75.9 67.8 76.4 67.8 76.7C67.7 77.0 67.5 77.4 67.4 77.6C67.2 77.8 67.0 78.2 67.0 78.5C66.9 78.7 66.7 79.2 66.5 79.4C66.3 79.7 66.2 79.9 66.2 80.0C66.2 80.3 65.9 81.0 65.7 81.3C65.5 81.5 65.3 81.8 65.2 82.1C65.1 82.3 64.9 82.7 64.8 82.9C64.6 83.1 64.4 83.5 64.3 83.7C64.2 84.0 64.0 84.3 63.9 84.4C63.8 84.5 63.6 84.9 63.4 85.2C63.3 85.6 63.1 85.9 63.0 86.0C63.0 86.0 62.8 86.3 62.6 86.7C62.4 87.0 62.1 87.4 62.0 87.5C61.9 87.7 61.7 87.9 61.6 88.1C61.1 89.1 58.1 92.3 57.1 92.9C56.9 93.0 56.5 93.3 56.3 93.5C56.1 93.7 55.8 93.8 55.8 93.8C55.7 93.8 55.4 94.0 55.2 94.2C54.9 94.4 54.5 94.6 54.2 94.6C54.0 94.7 53.5 94.9 53.2 95.1C52.7 95.4 52.5 95.5 51.7 95.5C51.2 95.6 50.3 95.7 49.7 95.8C48.5 96.0 48.3 96.0 47.1 95.8ZM34.8 85.1C34.7 85.0 34.5 84.7 34.2 84.3C34.0 84.0 33.6 83.4 33.4 83.1C33.1 82.7 32.8 82.3 32.7 82.1C32.6 81.8 32.3 81.4 32.1 81.2C31.9 80.9 31.7 80.6 31.7 80.6C31.7 80.5 31.5 80.2 31.3 79.8C31.0 79.4 30.9 79.1 30.8 78.6C30.8 78.2 30.7 77.6 30.6 77.1C30.5 76.5 30.5 75.9 30.7 74.9C30.9 72.3 31.0 71.9 31.3 71.5C31.4 71.3 31.6 70.8 31.7 70.5C31.8 70.2 32.0 69.8 32.2 69.6C32.3 69.4 32.5 69.1 32.6 68.9C32.7 68.7 32.9 68.3 33.0 68.1C33.2 67.9 33.5 67.6 33.6 67.3C33.7 67.1 33.9 66.8 34.0 66.7C34.1 66.6 34.5 66.1 35.0 65.6C36.1 64.0 36.5 63.6 37.3 62.7C37.8 62.2 38.3 61.6 38.5 61.4C38.8 61.1 39.8 60.0 40.9 58.9C43.7 56.1 45.0 54.5 46.0 52.8C46.2 52.3 46.6 51.7 46.8 51.5C47.0 51.2 47.2 50.9 47.2 50.6C47.3 50.4 47.5 50.0 47.7 49.7C48.1 49.0 48.3 46.9 48.1 45.8C47.9 44.7 48.5 44.3 49.0 45.3C49.1 45.5 49.4 45.9 49.5 46.1C49.9 46.6 51.1 48.2 51.6 49.1C51.8 49.4 52.1 49.9 52.4 50.2C52.6 50.5 52.8 50.9 52.8 51.2C52.9 51.5 53.0 52.0 53.1 52.3C53.6 54.4 51.7 59.2 49.2 62.1C48.9 62.3 48.7 62.7 48.5 62.8C48.1 63.3 46.8 64.7 44.0 67.7C41.0 70.9 40.1 71.9 39.1 73.3C38.9 73.6 38.7 73.8 38.6 73.9C38.5 73.9 38.3 74.2 38.2 74.5C38.0 74.8 37.8 75.1 37.7 75.2C37.6 75.3 37.4 75.6 37.3 76.0C37.2 76.3 37.0 76.7 36.8 76.9C36.7 77.1 36.5 77.4 36.5 77.7C36.4 77.9 36.2 78.3 36.1 78.7C35.8 79.2 35.7 79.5 35.6 80.3C35.6 80.8 35.5 81.6 35.4 82.0C35.3 82.7 35.3 83.0 35.5 83.6C35.7 84.8 35.4 85.6 34.8 85.1ZM26.7 68.1C26.6 68.0 26.4 67.7 26.2 67.4C26.1 67.1 25.7 66.5 25.3 66.0C24.9 65.5 24.4 64.7 24.1 64.3C23.8 63.8 23.4 63.3 23.2 63.1C23.0 62.9 22.8 62.5 22.8 62.2C22.7 62.0 22.5 61.6 22.3 61.3C22.1 61.1 21.8 60.7 21.7 60.5C21.6 60.3 21.5 60.1 21.4 60.1C21.4 60.1 21.3 60.0 21.3 59.9C21.3 59.7 21.4 59.7 21.9 59.9C22.4 60.3 22.6 60.1 22.6 59.0C22.6 58.2 22.7 57.9 22.9 57.5C23.3 56.6 23.9 55.7 24.1 55.4C24.3 55.2 24.6 54.9 24.7 54.7C25.7 53.4 28.6 50.7 32.7 47.4C35.8 45.0 39.0 41.2 39.0 40.1C39.0 39.9 39.1 39.6 39.3 39.2C39.9 38.0 39.9 36.6 39.3 35.6C39.2 35.3 39.0 34.9 38.9 34.7C38.9 34.3 38.9 34.3 39.3 34.3C39.7 34.3 39.7 34.4 40.0 34.9C40.1 35.2 40.3 35.6 40.4 35.7C40.6 35.8 40.8 36.1 41.0 36.4C41.3 37.0 41.5 37.3 42.6 38.9C43.3 39.9 43.5 40.3 44.2 41.8C44.6 42.8 44.6 42.8 44.6 44.5C44.6 46.3 44.6 46.3 43.9 47.6C43.5 48.5 43.0 49.3 42.5 50.0C41.1 51.7 40.4 52.3 37.8 54.5C37.3 54.9 36.5 55.5 36.0 56.0C35.5 56.4 34.7 57.1 34.3 57.4C33.6 58.0 32.2 59.4 31.6 60.0C31.5 60.1 31.3 60.3 31.2 60.4C30.2 61.2 28.6 63.3 28.3 64.1C28.2 64.4 27.9 64.9 27.8 65.2C27.6 65.6 27.5 65.9 27.5 66.7C27.5 68.1 27.3 68.5 26.7 68.1ZM55.6 62.3C55.6 62.2 55.6 62.1 55.7 62.1C55.8 62.0 55.9 61.7 56.0 61.2C56.2 60.8 56.4 60.3 56.6 60.0C56.8 59.8 56.9 59.6 56.9 59.5C56.9 59.1 57.2 57.9 57.4 57.5C58.1 56.1 58.1 50.5 57.4 49.1C57.3 48.8 57.1 48.2 57.0 47.8C57.0 47.4 56.8 46.9 56.7 46.7C56.5 46.5 56.3 46.1 56.3 45.8C56.2 45.6 56.0 45.1 55.8 44.9C55.6 44.6 55.4 44.2 55.3 43.9C55.1 43.5 54.5 42.6 53.0 40.6C52.1 39.4 50.1 37.4 45.6 33.1C38.1 25.8 36.4 23.1 35.7 17.3C35.5 15.6 35.5 14.6 35.7 13.5C35.8 13.0 35.9 12.4 35.9 12.1C35.9 11.6 35.9 11.3 36.5 9.5C36.8 8.5 36.8 8.5 38.8 6.5C39.9 5.4 40.9 4.3 41.1 4.2C41.3 4.0 42.0 3.4 42.6 2.8C43.3 2.2 44.0 1.6 44.2 1.5C44.4 1.4 44.8 1.2 45.0 1.0C45.3 0.8 45.8 0.7 46.0 0.6C46.3 0.6 46.9 0.4 47.3 0.3C48.4 -0.0 50.3 -0.0 51.9 0.3C52.5 0.4 53.4 0.6 53.8 0.7C54.2 0.7 54.7 0.9 55.0 1.1C55.2 1.2 55.7 1.4 56.1 1.5C56.5 1.6 56.9 1.8 57.1 2.0C57.3 2.1 57.7 2.4 58.0 2.5C59.3 3.1 61.4 5.0 62.6 6.5C63.1 7.1 63.3 7.5 63.7 8.3C63.8 8.5 64.0 8.9 64.1 9.1C64.6 10.2 64.8 13.1 64.5 15.1C64.2 16.4 64.2 16.4 63.6 17.0C62.9 17.8 62.7 17.8 62.9 17.0C63.3 14.4 62.5 11.3 60.8 9.0C60.4 8.5 58.2 6.3 58.0 6.3C58.0 6.3 57.7 6.1 57.5 5.9C57.2 5.7 56.8 5.4 56.6 5.3C56.5 5.3 56.2 5.1 56.1 5.0C56.0 4.9 55.7 4.7 55.4 4.5C55.0 4.4 54.5 4.2 54.2 4.0C53.9 3.9 53.5 3.7 53.2 3.6C52.9 3.5 52.4 3.4 52.2 3.3C51.4 2.9 47.6 2.4 46.5 2.6C43.3 3.1 42.3 3.6 41.8 5.0C41.3 6.5 41.4 12.6 42.0 14.0C42.1 14.3 42.2 14.9 42.3 15.2C43.2 18.3 46.3 22.3 53.2 28.7C55.6 30.9 58.4 33.8 59.0 34.6C60.0 35.9 61.7 38.6 61.8 39.2C61.9 39.4 62.1 39.8 62.2 40.1C62.4 40.5 62.6 41.0 62.7 41.4C62.8 41.7 63.0 42.3 63.1 42.6C63.5 43.5 63.6 45.2 63.5 48.3C63.5 50.9 63.5 50.9 63.1 51.9C62.9 52.5 62.6 53.2 62.6 53.4C62.5 53.7 62.3 54.1 62.2 54.4C62.0 54.6 61.9 55.0 61.8 55.2C61.4 56.1 59.8 58.6 59.1 59.3C58.8 59.5 58.2 60.2 57.7 60.7C57.2 61.3 56.6 61.8 56.4 61.9C56.2 62.0 56.0 62.2 56.0 62.3C55.9 62.5 55.6 62.6 55.6 62.3ZM20.3 59.2C20.3 59.2 20.1 58.9 19.9 58.5C19.6 57.9 18.2 55.8 17.7 55.2C17.3 54.8 16.5 53.4 16.3 52.9C16.3 52.7 16.1 52.2 15.9 51.9C15.5 51.0 15.4 49.3 15.8 48.4C15.9 48.0 16.1 47.4 16.3 47.0C16.9 45.2 20.0 41.9 22.2 40.5C23.2 39.9 26.7 37.4 27.4 36.9C27.9 36.5 28.3 36.1 28.5 36.0C28.8 35.8 29.4 35.2 30.4 34.1C31.3 33.1 31.6 32.6 31.8 32.2C31.9 32.0 32.1 31.6 32.3 31.4C32.4 31.3 32.6 30.8 32.7 30.5C32.8 30.1 32.9 29.6 33.1 29.4C33.3 28.9 33.4 26.7 33.2 26.1C33.1 25.6 34.3 26.9 34.8 27.7C35.0 28.1 35.4 28.8 35.7 29.2C36.7 30.4 37.1 31.1 37.2 31.4C37.3 31.6 37.5 31.9 37.7 32.1C38.1 32.6 38.8 33.6 38.8 33.9C38.8 34.0 38.6 34.2 38.4 34.4C38.1 34.7 38.1 34.7 38.1 35.8C38.1 37.0 38.1 37.1 37.1 39.1C36.6 40.2 34.5 42.4 33.2 43.5C31.7 44.5 31.2 44.9 30.8 45.2C30.6 45.4 29.8 45.8 29.2 46.2C28.0 47.0 25.6 48.7 24.9 49.4C24.3 50.0 22.9 51.6 22.7 51.8C22.7 51.9 22.5 52.2 22.4 52.3C22.2 52.5 22.0 52.8 21.9 53.1C21.8 53.4 21.5 53.8 21.4 54.0C21.2 54.3 21.1 54.7 21.0 55.0C21.0 55.4 20.9 55.9 20.8 56.3C20.8 56.7 20.8 57.1 20.8 57.7C21.0 59.0 20.8 59.6 20.3 59.2ZM13.9 37.8C13.8 37.6 13.7 37.3 13.6 36.4C13.5 35.1 13.5 34.8 13.2 34.1C12.5 32.2 12.9 30.6 14.0 30.9C14.2 31.0 16.0 30.7 17.2 30.4C17.4 30.4 17.9 30.3 18.1 30.3C18.5 30.2 18.8 30.1 19.0 29.9C19.4 29.5 19.4 29.6 18.9 26.7C18.5 23.6 18.5 23.6 20.5 23.5C21.4 23.4 21.9 23.3 22.4 23.1C22.8 22.9 23.3 22.7 23.6 22.6C24.5 22.3 25.7 21.4 26.6 20.4C27.5 19.4 27.6 19.3 27.8 19.6C28.1 19.8 28.2 21.7 28.2 23.7C28.2 25.5 28.2 25.5 27.8 26.3C26.7 28.3 24.7 29.6 22.6 29.9C20.9 30.2 20.5 30.4 20.3 30.8C20.1 31.2 20.2 32.4 20.6 33.8C21.2 36.1 21.1 36.9 20.1 36.9C19.9 36.9 19.3 37.0 18.9 37.0C18.4 37.1 17.5 37.3 16.8 37.3C15.9 37.4 15.4 37.5 15.0 37.7C14.4 38.1 14.2 38.1 13.9 37.8ZM54.6 22.7C52.5 22.3 50.2 20.6 49.8 19.1C49.7 18.8 49.4 18.3 49.3 18.0C48.8 17.3 48.8 15.1 49.3 14.3C49.4 14.0 49.6 13.4 49.7 13.1C49.9 12.5 50.3 12.0 50.6 12.0C50.9 12.0 51.0 12.5 50.9 13.7C50.7 16.8 53.9 20.3 57.2 20.5C58.3 20.6 60.1 20.4 60.6 20.1C62.1 19.3 61.3 21.0 59.7 21.9C58.2 22.9 56.4 23.1 54.6 22.7Z"


def _mark(cls):
    return (f'<svg class="{cls}" viewBox="0 0 70.7 100" aria-hidden="true"><path fill="currentColor" fill-rule="evenodd" d="{_MARK_PATH}"/></svg>')


def _ltr(x):
    """عزل اتجاه التاريخ/الرقم عشان ما يتقلبش وسط العربي"""
    return "\u2066" + str(x) + "\u2069"


def _rtl(x):
    return "\u2067" + str(x) + "\u2069"


def _range_lab(x):
    """8–14 يوم: المدى الرقمي يفضل بترتيبه والكلمة العربي على شماله"""
    t = re.sub(r"[\d,]+\s*[–-]\s*[\d,]+", lambda m: _ltr(m.group()), str(x))
    return _rtl(t) if re.search(r"[\u0600-\u06FF]", t) else t


_NUM_RE = re.compile(r"(\d{4}-\d{2}-\d{2}|\d[\d,.]*%|\d{1,2}:\d{2})")


def _bidi(html):
    """يحمي النسب والتواريخ والساعات من القلب داخل النص العربي"""
    html = str(html).replace(" • ", "، ").replace(" — ", "، ")
    return "".join(p if p.startswith("<") else _NUM_RE.sub(r'<bdi dir="ltr">\1</bdi>', p)
                   for p in re.split(r"(<[^>]+>)", str(html)))


def _html(h):
    st.markdown(h, unsafe_allow_html=True)


def sec(title, sub=""):
    s = f'<span class="sub">{sub}</span>' if sub else ""
    _html(f'<div class="sec"><div class="sec-t">{title}</div>{s}</div>')


def chips(items):
    """items: list of (text, kind) kind in '', warn, bad, good — الرقم بعد النقطتين بيتكتب بولد"""
    out = []
    for t, k in items:
        a, sep, b = str(t).partition(": ")
        out.append(f'<span class="chip {k}">{a}: <b>{_bidi(b)}</b></span>' if sep else f'<span class="chip {k}">{t}</span>')
    _html(f'<div class="chips">{"".join(out)}</div>')


_SVG = {
    "wand": '<path d="M4 20L15 9M13.500 7.500l3 3"/><path d="M18 3v4M16 5h4M7 4v3M5.500 5.500h3M19 14v3M17.500 15.500h3"/>',
    "merge": '<path d="M6 4v4c0 4 6 4 6 8v4M18 4v4c0 4-6 4-6 8"/><path d="M9 17.500l3 3 3-3"/>',
    "mobile": '<rect x="7" y="3" width="10" height="18" rx="2.200"/><path d="M11 18h2"/>',
    "split": '<path d="M12 4v5M12 9c0 4-6 3-6 8v2M12 9c0 4 6 3 6 8v2"/><path d="M3.800 17L6 19.500 8.200 17M15.800 17l2.200 2.500 2.200-2.500"/>',
    "list": '<rect x="4.500" y="4" width="15" height="17" rx="2"/><path d="M9 2.800h6v2.800H9zM8.500 11l1.200 1.200 2-2.200M14 11.200h2.500M8.500 16l1.200 1.200 2-2.200M14 16.200h2.500"/>',
    "phone": '<path d="M6 3h3.5l1.8 4.6-2.3 1.7a12 12 0 0 0 5.7 5.7l1.7-2.3L21 14.500V18a3 3 0 0 1-3.200 3A16 16 0 0 1 3 6.200 3 3 0 0 1 6 3z"/>',
    "check": '<circle cx="12" cy="12" r="9"/><path d="M8 12.300l2.800 2.800L16.300 9.500"/>',
    "users": '<circle cx="9" cy="8" r="3.500"/><path d="M2.500 20a6.500 6.500 0 0 1 13 0"/><path d="M16 4.800a3.500 3.500 0 0 1 0 6.500M18 14.200a6.500 6.500 0 0 1 3.500 5.800"/>',
    "rate": '<path d="M3 17l6-6 4 4 8-9"/><path d="M15.500 6H21v5.500"/>',
    "money": '<rect x="2.500" y="6" width="19" height="12.500" rx="2"/><circle cx="12" cy="12.200" r="2.800"/><path d="M6 12.200h.01M18 12.200h.01"/>',
    "folder": '<path d="M3 6.500A1.500 1.500 0 0 1 4.500 5H9l2 2.500h8.500A1.500 1.500 0 0 1 21 9v9a1.500 1.500 0 0 1-1.500 1.500h-15A1.500 1.500 0 0 1 3 18z"/>',
    "alert": '<path d="M12 4l9 15.500H3z"/><path d="M12 10v4.500M12 17h.01"/>',
    "clock": '<circle cx="12" cy="12" r="9"/><path d="M12 7v5.300l3.500 2"/>',
    "cal": '<rect x="3.500" y="5" width="17" height="15.500" rx="2"/><path d="M3.500 10h17M8 3v4M16 3v4"/>',
    "broken": '<path d="M9 7H7a5 5 0 0 0 0 10h2M15 7h2a5 5 0 0 1 0 10h-2M8 12h2M14 12h2"/>',
    "shield": '<path d="M12 3l8 3v5.500c0 4.700-3.300 8-8 9.500-4.700-1.500-8-4.800-8-9.500V6z"/><path d="M8.800 12l2.300 2.300 4.200-4.500"/>',
    "doc": '<path d="M6 3h8.500L19 7.500V21H6z"/><path d="M9.500 12h6M9.500 16h6"/>',
}
_SVG_RULES = [("لم يتم", "alert"), ("المتابعات", "cal"), ("مشتبه", "alert"), ("اشتباه", "alert"), ("سلسلة", "clock"), ("تارجت", "rate"), ("متوقع", "rate"), ("مطلوب", "cal"), ("نمو", "rate"), ("لم يتم", "alert"), ("تم التغطية", "check"), ("تم تغير", "check"), ("منتظمة", "check"), ("متعثرة", "alert"), ("بدون سداد", "clock"), ("جديدة", "alert"), ("الجدولة", "cal"), ("جاهزة", "check"), ("مستبعدة", "alert"), ("مراجعة", "doc"), ("أرقام صحيحة", "check"), ("اتشالت", "alert"), ("من غير ملاحظات", "shield"), ("مكسور", "broken"), ("وعود", "cal"), ("الوعد", "cal"), ("محصلين", "users"), ("مدينين", "users"), ("الأكثر", "users"),
              ("إهمال", "clock"), ("مدة", "clock"), ("وسيط", "clock"), ("تأخر", "clock"), ("خطأ", "alert"), ("أخطاء", "alert"), ("عاجل", "alert"),
              ("نسبة", "rate"), ("متوسط السداد", "money"), ("مديونية", "money"), ("مبلغ", "money"), ("ناجح", "check"), ("إجراءات", "check"),
              ("مكالمات", "phone"), ("سدادات", "doc")]


def _kpi_icon(label, k=None):
    k = k or next((v for w_, v in _SVG_RULES if w_ in label), "folder")
    return ('<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.900" stroke-linecap="round" '
            f'stroke-linejoin="round">{_SVG[k]}</svg>')


def _spark(vals, color):
    """خط اتجاه صغير من القيم اليومية (من الأقدم على الشمال للأحدث على اليمين)"""
    v = [float(x) for x in vals]
    if len(v) < 3:
        return ""
    mx, n = max(v) or 1, len(v)
    pts = [(i * 200 / (n - 1), 31 - 27 * x / mx) for i, x in enumerate(v)]
    line = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
    return (f'<svg class="kpi-p" style="color:{color}" viewBox="0 0 200 34" preserveAspectRatio="none"><polygon points="0,34 {line} 200,34" fill="currentColor" opacity="0.120"/>'
            f'<polyline points="{line}" fill="none" stroke="currentColor" stroke-width="2" vector-effect="non-scaling-stroke" stroke-linejoin="round"/></svg>')


def _spark_vals(day):
    """القيم اليومية زي ما هي للفترات القصيرة، ومجموع كل أسبوع كامل للفترات الطويلة عشان الخط يبقى مقروء"""
    if len(day) < 2 or (day.index.max() - day.index.min()).days <= 45:
        return day
    wk = day.groupby(day.index - pd.to_timedelta((day.index.dayofweek + 1) % 7, unit="D")).sum()
    wk = wk.reindex(pd.date_range(wk.index.min(), wk.index.max(), freq="7D"), fill_value=0)
    return wk.iloc[1:-1] if len(wk) > 6 else wk


def kpi_row(items):
    """كروت المؤشرات. spark = قيم يومية لخط الاتجاه، bar = نسبة من 100 لشريط صغير"""
    html = [f'<div class="kgrid{" k6" if len(items) == 6 else ""}">']
    for it in items:
        c = it.get("color", SECONDARY)
        c = SECONDARY if c in (PRIMARY, ACCENT) else c
        sub = f'<div class="kpi-s">{_bidi(it["sub"])}</div>' if it.get("sub") else ""
        extra = _spark(it["spark"], c) if it.get("spark") is not None else ""
        if it.get("bar") is not None:
            extra = f'<div class="kpi-b"><i style="background:{c};width:{max(0, min(100, it["bar"])):.1f}%"></i></div>'
        html.append(
            f'<div class="kpi" style="--c:{c}"><div class="kpi-h"><div class="kpi-i" style="color:{c}">{_kpi_icon(it["label"])}</div><div class="kpi-l">{it["label"]}</div></div>'
            f'<div class="kpi-v{" txt" if it.get("text") else ""}"><bdi>{it["value"]}</bdi></div>{sub}{extra}</div>'
        )
    html.append("</div>")
    _html("".join(html))


def _ctrl_box(title="الملف والفلاتر"):
    return _box("ctrl_bar")


def _pop(where, label):
    """قائمة منبثقة (أو expander في النسخ القديمة)"""
    return where.popover(label, **_W) if hasattr(st, "popover") else where.expander(label)


def explain(text):
    _html(f'<div class="exp">{_bidi(text)}</div>')


def _ring(p, color, label):
    """حلقة نسبة"""
    r, c_ = 60, 2 * 3.14159 * 60
    return (f'<div class="ring"><svg viewBox="0 0 148 148"><circle cx="74" cy="74" r="{r}" fill="none" stroke="{LINE}" stroke-width="13"/>'
            f'<circle cx="74" cy="74" r="{r}" fill="none" stroke="{color}" stroke-width="13" stroke-linecap="round" '
            f'stroke-dasharray="{c_ * p / 100:.1f} {c_:.1f}" transform="rotate(-90 74 74)"/>'
            f'<text x="74" y="83" text-anchor="middle" direction="ltr" font-size="27" font-weight="700" fill="{INK}">{p:.1f}%</text></svg><div>{label}</div></div>')


def summary_box(title, lines, ring=""):
    li = "".join(f"<li>{_bidi(x)}</li>" for x in lines)
    _html(f'<div class="summary">{ring}<div><div class="st">{title}</div><ul>{li}</ul></div></div>')


def notes_list(lines):
    _html('<ul class="notes">' + "".join(f"<li>{_bidi(x)}</li>" for x in lines) + "</ul>")


def grp(text):
    _html(f'<div class="grp">{text}</div>')


def _logo_banner(title, sub, badge="", bg=None):
    """بانر التقرير باللوجو (جاهز للتصوير)"""
    b = f'<div class="rp-badge">{badge}</div>' if badge else ""
    _html(f'<div class="rp-banner" style="background:{bg or PRIMARY}">'
          f'<img src="data:image/png;base64,{EJADA_LOGO_B64}" alt="إجادة"/>'
          f'<div><div class="rp-t">{title}</div><div class="rp-s">{sub}</div></div>{b}{_mark("wm")}</div>')


def glossary(items, title="معنى المصطلحات"):
    with st.expander(title):
        st.markdown("\n".join(f"- **{k}**: {_bidi(v)}" for k, v in items), unsafe_allow_html=True)


def empty_state(title, body):
    _html(f'<div class="empty"><b>{title}</b>{body}</div>')


def rpct(a, b, nd=1):
    return round(a / b * 100, nd) if b else 0.0


def fmt_int(n):
    try:
        return f"{int(round(float(n))):,}"
    except Exception:
        return "0"


def fmt_money(n):
    try:
        n = float(n)
    except Exception:
        return "0"
    if abs(n) >= 1_000_000:
        return f"{n / 1_000_000:,.2f}M"
    if abs(n) >= 1_000:
        return f"{n / 1_000:,.1f}K"
    return f"{n:,.0f}"



# ===================== رسومات Plotly =====================
def style(fig, h=320, legend=True, title=None):
    fig.update_layout(
        height=h, margin=dict(l=8, r=8, t=44 if title else 12, b=8),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color=INK, size=13),
        showlegend=legend, legend=dict(orientation="h", y=-0.06, yanchor="top", x=0.5, xanchor="center"),
        hoverlabel=dict(font_family=FONT, bgcolor=CARD, font_color=INK, bordercolor=LINE),
    )
    if title:
        fig.update_layout(title=dict(text=title, x=0.5, font=dict(size=14)))
    try:
        fig.update_layout(barcornerradius=4)
    except Exception:   # نسخ Plotly الأقدم من 5.19
        pass
    fig.update_xaxes(gridcolor=LINE, zeroline=False, linecolor=LINE)
    fig.update_yaxes(gridcolor=LINE, zeroline=False)
    return fig


def _row_h(n):
    """ارتفاع موحّد للرسومات الأفقية حسب عدد الصفوف"""
    return max(230, 36 * n + 20)


def rtl_bars(fig, mx, room=1.3):
    """رسم أفقي عربي: الأسماء على اليمين والأعمدة بتمتد لليسار، والقيمة مكتوبة بدل المحور"""
    fig.update_xaxes(range=[max(mx, 1) * room, 0], showticklabels=False, showgrid=False, ticks="", showline=False, title=None)
    fig.update_yaxes(side="right", automargin=True, showgrid=False, ticks="", ticklabelstandoff=8, tickfont=dict(size=13, color=INK))
    fig.update_layout(bargap=0.36)
    return fig


def vbar_clean(fig, mx, h, legend=False, labels=True):
    """أعمدة رأسية: لو القيم مكتوبة فوق الأعمدة نشيل المحور والشبكة"""
    fig = style(fig, h, legend=legend)
    fig.update_yaxes(range=[0, max(mx, 1) * 1.16], showticklabels=not labels, showgrid=not labels, ticks="", title=None)
    fig.update_xaxes(showgrid=False, ticks="", title=None)
    return fig


def part_hbar(df, label, total, part, total_name, part_name, h=None):
    """الناجح من الإجمالي في صف واحد لكل محصل"""
    d = df.sort_values(total, ascending=True)
    fig = go.Figure()
    fig.add_bar(x=d[total], y=d[label], orientation="h", name=total_name, marker=dict(color=SKY),
                text=[_rtl(f"{int(p):,} من {int(t):,}") for p, t in zip(d[part], d[total])], textposition="outside",
                cliponaxis=False, hovertemplate="%{y}<br>" + total_name + ": %{x:,}<extra></extra>")
    fig.add_bar(x=d[part], y=d[label], orientation="h", name=part_name, marker=dict(color=SECONDARY),
                hovertemplate="%{y}<br>" + part_name + ": %{x:,}<extra></extra>")
    fig = style(fig, h or _row_h(len(d)) + 40)
    fig.update_layout(barmode="overlay", legend_traceorder="reversed")
    return rtl_bars(fig, d[total].max(), 1.55)


def show(fig, key=None):
    st.plotly_chart(fig, config={"displayModeBar": False}, key=key, **_W)


def card(title=None):
    _CARD_N[0] += 1
    c = _box(f"dcard_{_CARD_N[0]}")
    if title:
        c.markdown(f'<div class="ctitle">{title}</div>', unsafe_allow_html=True)
    return c


def donut(labels, values, colors, center=None, h=290):
    tot = sum(values) or 1
    fig = go.Figure(go.Pie(
        labels=[_range_lab(x) for x in labels], values=values, hole=0.68, domain=dict(x=[0.06, 0.94], y=[0.1, 0.94]), sort=False, direction="counterclockwise",
        marker=dict(colors=colors, line=dict(color=CARD, width=2)),
        # الشرايح الصغيرة نسبتها في الـ hover بس عشان الكتابة ما تتزاحمش
        text=[f"{v / tot * 100:.0f}%" if v / tot >= 0.06 else "" for v in values],
        textinfo="text", textposition="inside", insidetextorientation="horizontal", textfont=dict(size=13, color=ON),
        hovertemplate="%{label}: %{value:,} (%{percent})<extra></extra>",
    ))
    if center:
        fig.add_annotation(text=f"<b>{str(center).replace('<b>', '').replace('</b>', '')}</b>", x=0.5, y=0.52, showarrow=False, font=dict(size=28, color=INK, family=FONT))
    return style(fig, h)


def gauge(value, title, higher_is_better=True, h=250):
    good, mid, bad = (_rgba(c_, .22) for c_ in (GOOD, WARN, BAD))
    steps = (
        [dict(range=[0, 50], color=bad), dict(range=[50, 75], color=mid), dict(range=[75, 100], color=good)]
        if higher_is_better else
        [dict(range=[0, 25], color=good), dict(range=[25, 50], color=mid), dict(range=[50, 100], color=bad)]
    )
    fig = go.Figure(go.Indicator(
        mode="gauge+number", value=value,
        number=dict(suffix="%", font=dict(size=36, color=INK, family=FONT)),
        title=dict(text=title, font=dict(size=14, family=FONT)),
        gauge=dict(axis=dict(range=[0, 100], tickwidth=0), bar=dict(color=PRIMARY, thickness=0.28),
                   steps=steps, borderwidth=0),
    ))
    return style(fig, h, legend=False)


def hbar(df, label, value, color=SECONDARY, h=None, text_fmt="{:,.0f}", max_rows=15):
    d = df.sort_values(value, ascending=True)
    if max_rows:
        d = d.tail(max_rows)
    fig = go.Figure(go.Bar(
        x=d[value], y=d[label], orientation="h", marker=dict(color=color),
        text=[text_fmt.format(v) for v in d[value]], textposition="outside", cliponaxis=False,
        hovertemplate="%{y}: %{x:,.1f}<extra></extra>",
    ))
    return rtl_bars(style(fig, h or _row_h(len(d)), legend=False), d[value].max(), 1.22)


def stacked_hbar(df, label, parts, h=None, max_rows=15):
    """parts: list of (col, name, color)"""
    d = df.copy()
    d["_t"] = d[[p[0] for p in parts]].sum(axis=1)
    d = d.sort_values("_t", ascending=True).tail(max_rows)
    fig = go.Figure()
    for col, name, color in parts:
        fig.add_bar(y=d[label], x=d[col], name=name, orientation="h",
                    marker=dict(color=color), hovertemplate=name + ": %{x:,}<extra></extra>")
    fig.add_scatter(y=d[label], x=d["_t"], mode="text", showlegend=False, hoverinfo="skip",
                    text=[f"{int(v):,} " for v in d["_t"]], textposition="middle left", cliponaxis=False)
    fig = style(fig, h or _row_h(len(d)) + 40)
    fig.update_layout(barmode="stack")
    return rtl_bars(fig, d["_t"].max(), 1.12)


# ===================== Excel =====================
def make_workbook(sheets):
    """sheets: dict name -> DataFrame. بيرجع bytes لملف Excel منسّق (RTL + هيدر ملوّن + فلتر)"""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    buf = io.BytesIO()
    used = set()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, d in sheets.items():
            if d is None or not len(d):
                continue
            nm = re.sub(r"[\[\]\:\*\?\/\\]", " ", str(name))[:31].strip() or "Sheet"
            base, i = nm, 2
            while nm in used:
                nm = (base[:28] + f"_{i}")
                i += 1
            used.add(nm)
            out = d.copy()
            for c in out.columns:
                if pd.api.types.is_datetime64_any_dtype(out[c]):
                    out[c] = out[c].dt.strftime("%Y-%m-%d %H:%M").str.replace(" 00:00", "", regex=False)
            out.to_excel(writer, index=False, sheet_name=nm)
            ws = writer.sheets[nm]
            ws.sheet_view.rightToLeft = True
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            fill = PatternFill("solid", fgColor="0B2A6B")
            for cell in ws[1]:
                cell.fill = fill
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for idx, col in enumerate(out.columns, 1):
                try:
                    mx = max([len(str(col))] + [len(str(v)) for v in out[col].head(300).tolist()])
                except Exception:
                    mx = 12
                ws.column_dimensions[get_column_letter(idx)].width = min(max(10, mx + 2), 46)
    return buf.getvalue()


def download_btn(label, sheets, filename, key, primary=True):
    if not any(d is not None and len(d) for d in sheets.values()):
        st.caption("مفيش بيانات للتحميل")
        return
    st.download_button(
        label, data=make_workbook(sheets), file_name=filename, key=key,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary" if primary else "secondary", **_DL, **_W,
    )


_MONEY_WORDS = ("تارجت", "مبلغ", "مديوني", "amount", "payment", "متوسط السداد", "المدفوع")


def _table_cfg(d, progress_cols=None):
    """عناوين عربية مظبوطة الاتجاه + تواريخ من غير 00:00:00 + فواصل آلاف للمبالغ"""
    cc, cfg = st.column_config, {}
    for c in d.columns:
        name = str(c)
        lab = _rtl(name) if re.search(r"[\u0600-\u06FF]", name) else name
        col = d[c]
        if (progress_cols or {}).get(c):
            cfg[c] = cc.ProgressColumn(lab, min_value=0, max_value=progress_cols[c], format="%.1f")
        elif pd.api.types.is_datetime64_any_dtype(col):
            v = col.dropna()
            day = bool(len(v)) and bool((v == v.dt.normalize()).all())
            cfg[c] = cc.DateColumn(lab, format="YYYY-MM-DD") if day else cc.DatetimeColumn(lab, format="YYYY-MM-DD HH:mm")
        elif _ver() >= (1, 45) and pd.api.types.is_numeric_dtype(col) and any(k in name.lower() for k in _MONEY_WORDS):
            cfg[c] = cc.NumberColumn(lab, format="localized")
        else:
            cfg[c] = cc.Column(lab)
    return cfg


def _is_phone():
    try:
        return "Mobi" in (st.context.headers.get("User-Agent") or "")
    except Exception:
        return False


def _fits(d):
    """هل الجدول هيبان كله من غير سحب جانبي؟ (تقدير من طول النصوص)"""
    head = d.head(40)
    return sum(min(300, 24 + 7 * max([len(str(c))] + [min(len(str(v)), 10 if hasattr(v, "year") else 60) for v in head[c]]))
               for c in d.columns) <= 1230


def df_view(d, height=380, progress_cols=None):
    # من غير صفوف فاضية تحت الجدول القصير
    kw = {} if height is None else {"height": min(height, 38 + 35 * max(1, len(d)))}
    if d.columns.is_unique:   # خانة فاضية بدل كلمة None
        d = d.copy()
        for c in d.columns[[t == object for t in d.dtypes]]:
            v = d[c].dropna()
            if len(v) and v.map(lambda x: hasattr(x, "year")).all():
                d[c] = d[c].map(lambda x: "" if pd.isna(x) else f"{x:%Y-%m-%d}")
            elif len(v) < len(d) and v.map(lambda x: isinstance(x, str)).all():
                d[c] = d[c].fillna("")
        for c in d.select_dtypes("datetime").columns:
            if d[c].isna().any():
                f = "%Y-%m-%d" if (d[c].dropna() == d[c].dropna().dt.normalize()).all() else "%Y-%m-%d %H:%M"
                d[c] = d[c].dt.strftime(f).fillna("")
    if not d.columns.is_unique:
        st.dataframe(d, hide_index=True, **kw, **_W)
        return
    if not _is_phone() and _fits(d):   # الجدول اللي بيبان كله: أول عمود على اليمين
        kw["column_order"] = list(d.columns)[::-1]
    st.dataframe(d, column_config=_table_cfg(d, progress_cols), hide_index=True, **kw, **_W)


def df_show(d, height=None):
    df_view(d, height=height)


# ============================================================================
#                         ⑨  داشبورد النشاط
# ============================================================================
ACT_KW = ("collector", "محصل", "notes", "ناجحه", "created", "مده", "account")

# (key, label, exact candidates, contains, exclude)
ACT_FIELDS = [
    ("portfolio", "المحفظة", ["Portfolio Name", "Portfolio", "اسم المحفظة"], ["portfolio", "محفظ"], None),
    ("collector", "اسم المحصل", ["Collector", "اسم المحصل", "المحصل", "Agent"], ["collector", "محصل", "agent"], None),
    ("account", "رقم الحساب", ["Customer Account Number", "Account Number", "رقم الاكونت", "رقم الحساب"], ["account", "اكونت"], None),
    ("created", "تاريخ المكالمة (Created on)", ["Created on", "CREATED ON"], ["created on", "createdon"], ["by"]),
    ("time", "الوقت", ["الوقت", "وقت"], ["وقت"], None),
    ("duration", "مدة المكالمة", ["مدة المكالمة", "المدة", "Duration"], ["مده", "duration"], None),
    ("debtor", "المدين", ["Debtor", "Debitor", "المدين"], ["debtor", "debitor", "مدين"], None),
    ("notes", "الإفادة / Notes", ["Notes", "ملاحظات", "الإفادة"], ["notes", "ملاحظ", "افاده"], None),
    ("success", "ناجحة", ["ناجحه", "ناجحة", "Success"], ["ناجح", "success"], None),
    ("claim", "المطالبة (Claim)", ["Claim", "Claims"], [], None),
    ("classification", "Classification", ["Classification", "تصنيف"], ["classification", "تصنيف"], None),
    ("due", "Due Date", ["Due Date", "Follow up Due Date"], ["due date"], None),
    ("final", "Final State", ["Final State"], ["final state"], None),
    ("main", "Main State", ["Main State"], ["main state"], None),
    ("sub", "Sub State", ["Sub State"], ["sub state"], None),
    ("atype", "Activity Type", ["Activity Type"], ["activity type"], None),
    ("assign", "Claim/Assign Date", ["Claim/Assign Date", "Claim Assign Date"], ["assign"], None),
    ("debit", "Claim/Debit Date", ["Claim/Debit Date", "Claim Debit Date"], ["debit date", "claim/debit"], None),
]

# ---- تصنيف الإفادة (Notes) إلى معنى فعلي ----
L_CLOSED = "رقم مغلق / غير صحيح"
L_NOANS = "لا يرد / مشغول"
L_REFUSE = "رفض / إنكار"
L_PROMISE = "وعد / اتفاق سداد"
L_THIRD = "تواصل مع طرف ثالث"
L_WAIT = "انتظار جهة / مستند"
L_EMPTY = "بدون إفادة"
L_OTHER = "غير مصنّف"

NOTE_RULES = [
    (L_CLOSED, ["مغلق", "مقفل", "خارج الخدمه", "خارج التغطيه", "غير متاح", "غير صحيح", "رقم خطا", "رقم غلط",
                "غلط", "لا يخصه", "ليس رقمه", "غير موجود", "الرقم غير"]),
    (L_NOANS, ["لا يرد", "لايرد", "لم يرد", "ما يرد", "مارد", "ما رد", "مشغول", "رن", "يرن", "لا يوجد رد", "بدون رد"]),
    (L_REFUSE, ["رافض", "رفض", "يرفض", "ينكر", "لا يعترف"]),
    (L_PROMISE, ["وعد", "وعود", "واعد", "بيسدد", "هيسدد", "سيسدد", "يسدد", "سداد يوم", "دفعات", "تقسيط",
                 "هيدفع", "بيدفع", "جدول", "جدوله"]),
    (L_THIRD, ["والد", "اخو", "اخت", "زوج", "زوجه", "سائق", "ابن", "ابنه", "قريب", "كفيل", "ام العميل"]),
    (L_WAIT, ["انتظار", "بانتظار", "مستند", "اعاده", "مطالبه", "سبب الرجوع", "قيد"]),
]
LABEL_COLORS = {
    L_CLOSED: BAD, L_NOANS: WARN, L_REFUSE: VIOLET, L_PROMISE: GOOD,
    L_THIRD: ACCENT, L_WAIT: SKY, L_EMPTY: GRAY, L_OTHER: "#C9D2DE",
}
FIX_STATE = {
    L_CLOSED: "لم يتم الوصول — رقم مغلق/خاطئ (+ بحث عن أرقام بديلة)",
    L_NOANS: "لم يتم الوصول — لا يرد (+ إعادة محاولة)",
    L_WAIT: "معلّق بانتظار جهة/مستند (مش تواصل مع العميل)",
    L_EMPTY: "استكمل الإفادة",
}
REACH_WORDS = ["تم الوصول", "متجاوب", "تم التواصل", "واعد", "تم ابلاغ", "تم الاتصال", "ابلاغ العميل", "ايجابي"]
NOREACH_WORDS = ["لم يتم الوصول", "لا يرد", "لايرد", "مغلق", "غير متاح"]


def classify_note(text):
    """يرجع (label, no_contact, pending_only)"""
    t = norm_ar(text)
    if not t or t in ("nan", "none"):
        return L_EMPTY, False, False
    toks = set(re.findall(r"[\w\u0600-\u06FF]+", t))
    cats = []
    for lab, kws in NOTE_RULES:
        for k in kws:
            if (" " in k and k in t) or k in toks or (len(k) >= 4 and k in t):
                cats.append(lab)
                break
    cs = set(cats)
    contact = cs & {L_PROMISE, L_REFUSE, L_THIRD}
    nocontact = bool(cs & {L_CLOSED, L_NOANS}) and not contact
    if nocontact:
        label = L_CLOSED if L_CLOSED in cs else L_NOANS
    else:
        label = next((x for x in (L_PROMISE, L_REFUSE, L_THIRD, L_WAIT) if x in cs), L_OTHER)
    return label, nocontact, cs == {L_WAIT}


def _col(w, key, m):
    return w[m[key]] if m.get(key) and m[key] in w.columns else pd.Series([None] * len(w), index=w.index)


def prepare_activity(df, m):
    """يبني الأعمدة القياسية (_xxx) فوق بيانات النشاط"""
    w = df.copy()
    w["_coll_raw"] = _col(w, "collector", m).astype(str).str.strip()
    w["_coll"] = w["_coll_raw"].map(short_name)
    w["_acc"] = _col(w, "account", m).map(norm_id)
    w["_port"] = _col(w, "portfolio", m).astype(str).replace({"nan": "—", "None": "—"})
    w["_debtor"] = _col(w, "debtor", m).map(norm_id)
    w["_claim"] = _col(w, "claim", m).map(norm_id)

    dt = to_dt(_col(w, "created", m))
    if m.get("time") and dt.notna().any() and (dt.dt.hour.fillna(0) == 0).all():
        tt = pd.to_datetime(_col(w, "time", m).astype(str), errors="coerce")
        secs = tt.dt.hour * 3600 + tt.dt.minute * 60 + tt.dt.second
        dt = dt.dt.normalize() + pd.to_timedelta(secs.fillna(0), unit="s")
    w["_dt"] = dt
    w["_date"] = dt.dt.normalize()
    w["_hour"] = dt.dt.hour

    dur = to_num(_col(w, "duration", m))
    w["_seconds_fix"] = False
    if dur.notna().sum() and dur.quantile(0.95) > 120:
        dur = dur / 60.0
        w["_seconds_fix"] = True
    w["_dur"] = dur

    sc = _col(w, "success", m)
    s = to_num(sc)
    if s.notna().sum() == 0 and m.get("success"):
        s = sc.astype(str).map(lambda x: 1.0 if ("ناجح" in x and "غير" not in x) else 0.0)
    w["_succ"] = s.fillna(0).clip(0, 1)

    # تصنيف الإفادة (على القيم الفريدة عشان السرعة)
    notes = _col(w, "notes", m).fillna("").astype(str)
    uniq = {u: classify_note(u) for u in notes.unique()}
    w["_notes"] = notes
    w["_nlab"] = notes.map(lambda x: uniq[x][0])
    w["_nocontact"] = notes.map(lambda x: uniq[x][1])
    w["_pending"] = notes.map(lambda x: uniq[x][2])

    # الحالة المسجّلة في السيستم
    parts = [_col(w, k, m).fillna("").astype(str) for k in ("final", "main", "sub", "classification")
             if m.get(k)]
    has_state = len(parts) > 0
    if has_state:
        txt = parts[0]
        for p in parts[1:]:
            txt = txt + " | " + p
        norm = txt.map(norm_ar)
        reach = norm.map(lambda x: any(k in x for k in map(norm_ar, REACH_WORDS)))
        noreach = norm.map(lambda x: any(k in x for k in map(norm_ar, NOREACH_WORDS)))
        w["_reached_reg"] = reach & ~noreach
        show_parts = [_col(w, k, m).fillna("").astype(str) for k in ("main", "sub") if m.get(k)]
        if not show_parts:
            show_parts = parts[:1]
        st_txt = show_parts[0]
        for p in show_parts[1:]:
            st_txt = st_txt + " | " + p
        w["_state_show"] = st_txt
    else:
        w["_reached_reg"] = False
        w["_state_show"] = ""
    w["_has_state"] = has_state
    for _k, _c in (("sub", "_sub"), ("main", "_main"), ("final", "_final")):
        if m.get(_k):
            raw_s = _col(w, _k, m)
            w[_c] = raw_s.astype(str).str.strip().mask(blank_mask(raw_s), BLANK_LABEL)
        else:
            w[_c] = BLANK_LABEL

    empty = w["_nlab"] == L_EMPTY
    w["_flag"] = np.where(
        w["_reached_reg"] & w["_nocontact"], "خطأ مؤكد",
        np.where(w["_reached_reg"] & (w["_pending"] | empty), "للمراجعة", ""),
    )
    w["_short"] = w["_dur"] < 0.5
    w["_due"] = to_dt(_col(w, "due", m)) if m.get("due") else pd.NaT
    w["_assign_y"] = to_dt(_col(w, "assign", m)).dt.year if m.get("assign") else np.nan
    w["_debit_y"] = to_dt(_col(w, "debit", m)).dt.year if m.get("debit") else np.nan
    return w


# ---------- مكونات مشتركة: واجهة الاستبعاد ----------
def exclusion_ui(raw, port_cols, coll_col, prefix, boxed=True):
    """بيرجع (names_sel, extra_terms, require_collector). boxed=False لما يتحط جوه expander تاني"""
    from contextlib import nullcontext
    with (_pop(boxed if hasattr(boxed, "popover") else st, "استبعاد المحافظ") if boxed else nullcontext()):
        st.caption(
            "بيتم استبعاد (Archive / PIM / Missing Documents / Hold) تلقائيًا حتى لو الكود اتكتب باسم مختلف. "
            "تقدر تضيف أو تشيل أي محفظة من القائمة."
        )
        if port_cols:
            vals = sorted({str(v) for pc in port_cols for v in raw[pc].dropna().unique()})
            auto = detect_excluded_values(raw, port_cols)
        elif coll_col:
            vals = sorted({str(v) for v in raw[coll_col].dropna().unique() if matches_exclude(v)})
            auto = vals[:]
        else:
            vals, auto = [], []
        names_sel = st.multiselect("المحافظ المستبعدة", options=sorted(set(vals) | set(auto)),
                                   default=auto, key=f"{prefix}_ex_names")
        c1, c2 = st.columns(2)
        extra = c1.text_input("كلمات إضافية للاستبعاد (افصل بفاصلة)", key=f"{prefix}_ex_extra",
                              placeholder="مثال: Legal, Closed")
        req = c2.checkbox("استبعاد الصفوف اللي مفيهاش اسم محصل صالح", value=True, key=f"{prefix}_ex_req")
        extra_terms = [x.strip() for x in re.split(r"[,،]", extra or "") if x.strip()]
    return names_sel, extra_terms, req


_GX_COLL_CANDS = ["Sales Person", "SalesPerson", "Collector", "اسم المحصل", "المحصل", "Agent", "Create By", "Created By"]


def global_exclusion_ui():
    """إعداد الاستبعاد التلقائي لأدوات النشاط والمحفظة (الداشبوردين ليهم إعدادهم الخاص)"""
    with _pop(st, "الاستبعاد التلقائي"):
        st.caption("محافظ Archive وPIM وMissing Documents وHold بتتشال قبل أي حساب، في كل أدوات النشاط والمحفظة.")
        c1, c2, c3 = st.columns([1, 2, 2])
        c1.checkbox("مفعّل", value=True, key="gx_on")
        c2.text_input("كلمات إضافية للاستبعاد (افصل بفاصلة)", key="gx_extra", placeholder="مثال: Legal, Closed")
        c3.checkbox("استبعاد الصفوف اللي مفيهاش اسم محصل صالح", value=True, key="gx_req")


def apply_global_exclusion(df):
    """بيشيل المحافظ المستبعدة + الصفوف بدون اسم محصل من أي DataFrame اتقرى"""
    try:
        if df is None or not len(df) or not st.session_state.get("gx_on", True):
            return df
        extra = [x.strip() for x in re.split(r"[,،]", st.session_state.get("gx_extra", "") or "") if x.strip()]
        pcols = portfolio_columns(df)
        coll = pick(df, _GX_COLL_CANDS, ["sales person", "collector", "محصل"])
        names = detect_excluded_values(df, pcols)
        req = bool(st.session_state.get("gx_req", True)) and bool(coll)
        if not pcols and not coll and not extra:
            return df
        kept, excl, _rep = apply_exclusions(df, pcols, coll, names, extra, req)
        if len(excl):
            _pb = _rep.attrs.get("kept_paid_before", 0)
            st.caption(f"تم استبعاد {len(excl):,} صف (محافظ مستبعدة / بدون اسم محصل / Closed) — المتبقي {len(kept):,}"
                       + (f" — وأبقيت {_pb:,} صف (مسدد مسبقًا) من غير محصل" if _pb else ""))
        return kept.reset_index(drop=True)
    except Exception as e:  # الاستبعاد ما يوقفش الصفحة
        st.warning(f"تعذر تطبيق الاستبعاد التلقائي: {e}")
        return df


def exclusion_summary(n_raw, n_kept, rep, where=None, lead=()):
    items = list(lead) + [(f"إجمالي الصفوف: {n_raw:,}", ""), (f"بعد الاستبعاد: {n_kept:,}", "good")]
    if n_raw - n_kept:
        items.append((f"مستبعد: {n_raw - n_kept:,}", "warn"))
    _pb = getattr(rep, "attrs", {}).get("kept_paid_before", 0)
    if _pb:
        items.append((f"أبقيت {_pb:,} صف (مسدد مسبقًا) من غير محصل", "good"))
    chips(items)
    if len(rep):
        with _pop(where or st, "تفاصيل الاستبعاد"):
            df_show(rep)


# ---------- فلاتر المحصل ----------
def _coll_names(series):
    return series.astype(str).str.strip().map(short_name)


def filter_by_collector(df, sel, col=None):
    """يرجع صفوف المحصلين المختارين بس (من غير اختيار = الكل)"""
    col = col or pick(df, _GX_COLL_CANDS, ["sales person", "collector", "محصل"])
    if not sel or not col or not len(df):
        return df
    return df[_coll_names(df[col]).isin(sel)].copy()


def collector_filter(df, key, col=None):
    """قايمة اختيار المحصل + تطبيقها على الجدول. بترجع (الجدول بعد الفلتر، الأسماء المختارة)"""
    col = col or pick(df, _GX_COLL_CANDS, ["sales person", "collector", "محصل"])
    if not col or not len(df):
        return df, []
    names = sorted({n for n in _coll_names(df[col]).unique() if valid_collector(n)})
    if len(names) < 2:
        return df, []
    sel = st.multiselect("المحصل", names, default=[], key=key, placeholder="كل المحصلين (اختار اسم أو أكتر)")
    return filter_by_collector(df, sel, col), sel


def who_txt(sel):
    """اسم المحصل المختار عشان يتكتب على التقرير"""
    if not sel:
        return ""
    if len(sel) == 1:
        return f"المحصل: {sel[0]}"
    return "المحصلين: " + "، ".join(sel) if len(sel) <= 3 else f"{len(sel)} محصلين مختارين"


def run_button(label, files, key, **kw):
    """زرار تشغيل بيفضل فعّال لنفس الملفات، عشان تغيير الفلتر يحدّث النتيجة على طول"""
    files = files if isinstance(files, (list, tuple)) else [files]
    sig = tuple(str(getattr(f, "file_id", None) or (f.name, f.size)) for f in files if f is not None)
    if st.button(label, type="primary", key=key, **kw):
        st.session_state["_ran_" + key] = sig
    return st.session_state.get("_ran_" + key) == sig


# ---------- بناء الأفكار / الأنشطة المقترحة ----------
def _list_cols(rows):
    out = pd.DataFrame({
        "المحصل": rows["_coll"], "رقم الحساب": rows["_acc"], "المدين": rows["_debtor"],
        "الإفادة": rows["_notes"], "الحالة المسجّلة": rows["_state_show"],
        "التاريخ": rows["_dt"], "المدة (د)": rows["_dur"].round(2),
    })
    return out.reset_index(drop=True)


def build_ideas(w, today):
    wa = w[w["_acc"] != ""].sort_values("_dt")
    if wa.empty:
        return []
    wa = wa.assign(_ct=(~wa["_nocontact"]) & wa["_nlab"].isin([L_PROMISE, L_REFUSE, L_THIRD]))
    g = wa.groupby("_acc")
    agg = pd.DataFrame({"att": g.size(), "noc": g["_nocontact"].sum(), "contact": g["_ct"].any()})
    last = g.tail(1).set_index("_acc").join(agg)
    ideas = []

    def add(name, desc, state, color, rows):
        ideas.append(dict(name=name, desc=desc, state=state, color=color, df=_list_cols(rows) if len(rows) else None, n=len(rows)))

    add("إعادة محاولة اتصال (وقت مختلف)", "آخر مكالمة لا يرد/مشغول ولسه أقل من 3 محاولات — جرّب صباحًا لو الأولى كانت مساءً والعكس",
        "لم يتم الوصول — إعادة محاولة", WARN, last[(last["_nlab"] == L_NOANS) & (last["att"] < 3)].reset_index())
    add("رسالة واتساب / SMS", "محاولتين فأكتر من غير أي تواصل فعلي — ابعت رسالة فيها رقم المطالبة وطريقة السداد",
        "تم ابلاغ العميل - واتساب", ACCENT, last[(last["noc"] >= 2) & (~last["contact"])].reset_index())
    add("تصعيد للمشرف / وسيلة بديلة", "3 محاولات فأكتر ومفيش وصول — تصعيد أو إنذار رسمي",
        "تصعيد", BAD, last[(last["att"] >= 3) & (~last["contact"])].reset_index())
    add("بحث عن أرقام بديلة", "الرقم مغلق أو غير صحيح — ابحث عن أرقام للمدين أو المالك أو المرجع",
        "لم يتم الوصول — بحث عن أرقام", VIOLET, last[last["_nlab"] == L_CLOSED].reset_index())
    due_ok = pd.Series(True, index=last.index)
    if "_due" in last.columns and last["_due"].notna().any():
        due_ok = (last["_due"] >= pd.Timestamp(today)) & (last["_due"] <= pd.Timestamp(today) + pd.Timedelta(days=3))
    add("تذكير بوعد قبل الاستحقاق", "وعد سداد تاريخه خلال 3 أيام — اتصال/رسالة تذكير قبل اليوم بيوم",
        "واعد بالسداد — تذكير", GOOD, last[(last["_nlab"] == L_PROMISE) & due_ok].reset_index())
    add("متابعة طرف ثالث / مستند", "الحالة معلّقة على جهة أو مستند — حدّد تاريخ متابعة واضح",
        "معلّق بانتظار جهة/مستند", SKY, last[last["_nlab"] == L_WAIT].reset_index())
    add("تواصل عبر مرجع (والد / قريب / سائق)", "اتواصل مع طرف ثالث — وثّق اسمه وصلته وموعد الرد",
        "تواصل عبر مرجع", ACCENT, last[last["_nlab"] == L_THIRD].reset_index())
    inst = last[last["_notes"].map(lambda x: any(k in norm_ar(x) for k in ("دفعات", "تقسيط", "جدول")))]
    add("جدولة دفعات", "العميل عرض سداد على دفعات — اتفاق مكتوب بمبلغ وتاريخ كل دفعة",
        "جدولة", PRIMARY, inst.reset_index())
    return ideas


# ---------- عرض: تبويبات داشبورد النشاط ----------
_DAYS_AR = {0: "الاثنين", 1: "الثلاثاء", 2: "الأربعاء", 3: "الخميس", 4: "الجمعة", 5: "السبت", 6: "الأحد"}
_WEEK_ORDER = [5, 6, 0, 1, 2, 3, 4]


def collector_table(w):
    g = w.groupby("_coll")
    t = pd.DataFrame({
        "المكالمات": g.size(),
        "الناجحة": g["_succ"].sum(),
        "متوسط المدة (د)": g["_dur"].mean(),
        "ساعات الحديث": g["_dur"].sum() / 60,
        "حسابات فريدة": g["_acc"].nunique(),
        "قصيرة <30ث %": g["_short"].mean() * 100,
        "وصول فعلي %": (1 - g["_nocontact"].mean()) * 100,
        "أخطاء تسجيل مؤكدة": g["_flag"].apply(lambda x: (x == "خطأ مؤكد").sum()),
    }).reset_index().rename(columns={"_coll": "المحصل"})
    t["نسبة النجاح %"] = t["الناجحة"] / t["المكالمات"] * 100
    if w["_has_state"].iloc[0]:
        t["وصول مسجّل %"] = g["_reached_reg"].mean().values * 100
    t["أخطاء تسجيل %"] = t["أخطاء تسجيل مؤكدة"] / t["المكالمات"] * 100
    return t.sort_values("المكالمات", ascending=False).round(2)


def tab_collectors(w, t):
    if t.empty:
        st.info("لا توجد بيانات")
        return
    explain("كارت لكل محصل: مكالماته ونتيجتها. مرتب بالأكتر مكالمات.")
    d = t[["المحصل", "المكالمات", "الناجحة", "نسبة النجاح %", "وصول فعلي %", "متوسط المدة (د)"]].copy()
    d.insert(4, "عدم الرد %", (100 - d["وصول فعلي %"]).round(2))
    d = d.drop(columns="وصول فعلي %")
    df_view(d, height=min(560, 60 + 36 * len(d)), progress_cols={"نسبة النجاح %": 100, "عدم الرد %": 100})
    download_btn("تحميل كارت المحصلين Excel", {"كارت المحصلين": d}, f"EJADA_activity_collectors_{datetime.today():%Y-%m-%d}.xlsx", "act_coll_dl", primary=False)


def _idea_prio(name):
    if any(k in name for k in ("تصعيد", "تذكير بوعد")):
        return 1
    if any(k in name for k in ("إعادة محاولة", "واتساب", "بحث عن أرقام", "جدولة")):
        return 2
    return 3


def tab_ideas(w, today):
    ideas = build_ideas(w, today)
    if not ideas:
        st.info("محتاج عمود رقم الحساب عشان أطلّع الأفكار")
        return
    explain("أنشطة مقترحة اتولّدت من الشيت نفسه، مرتبة بالأولوية. كل نشاط جنبه عدد الحسابات المستهدفة والحالة اللي تتسجل بعد التنفيذ، وتقدر تحمّل القوايم جاهزة.")
    total = sum(i["n"] for i in ideas)
    kpi_row([
        dict(label="إجمالي الإجراءات المقترحة", value=fmt_int(total), sub=f"{sum(1 for i in ideas if i['n'])} نوع نشاط", color=PRIMARY),
        dict(label="عاجل", value=fmt_int(sum(i["n"] for i in ideas if _idea_prio(i["name"]) == 1)), sub="تصعيد • تذكير بوعد", color=BAD),
    ])
    heads = {1: (BAD, "عاجل: اتحرك فيهم النهارده"), 2: (WARN, "مهم: الأسبوع ده"), 3: (SECONDARY, "متابعة عادية")}
    for p in (1, 2, 3):
        grp_items = [i for i in ideas if _idea_prio(i["name"]) == p and i["n"] > 0]
        if not grp_items:
            continue
        color, label = heads[p]
        rows = "".join(
            f'<div class="idea"><div class="n">{it["n"]:,}</div><div><div class="t">{it["name"]}</div><div class="d">{it["desc"]}</div></div>'
            f'<div class="s">الحالة بعد التنفيذ<b>{it["state"]}</b></div></div>'
            for it in sorted(grp_items, key=lambda x: -x["n"]))
        _html(f'<div class="prio"><i style="background:{color}"></i>{label}</div><div class="ideas">{rows}</div>')
    if not any(i["n"] for i in ideas):
        st.success("مفيش إجراءات مقترحة دلوقتي")
    summ = pd.DataFrame([{"الأولوية": {1: "عاجل", 2: "مهم", 3: "متابعة"}[_idea_prio(i["name"])], "النشاط": i["name"], "العدد": i["n"],
                          "الوصف": i["desc"], "الحالة بعد التنفيذ": i["state"]} for i in ideas]).sort_values(["الأولوية", "العدد"], ascending=[True, False])
    sheets = {"ملخص الأنشطة": summ}
    for i in ideas:
        if i["df"] is not None:
            sheets[i["name"][:28]] = i["df"]
    download_btn("تحميل قوائم الأنشطة المقترحة Excel", sheets, f"EJADA_activity_ideas_{datetime.today():%Y-%m-%d}.xlsx", "act_ideas_dl")


REPORT_PAL = {
    "أزرق": dict(dark=SECONDARY, mid=SECONDARY, light=SKY, accent=ACCENT, grad=_T["side"] if _T["dark"] else PRIMARY),
}


def activity_notes(w, rt, hh):
    """ملاحظات مكتوبة من الداتا (HTML آمن: الأسماء متعمل لها escape)"""
    import html as _h
    esc = lambda x: _h.escape(str(x))
    n = len(w)
    succ = int(w["_succ"].sum())
    rate = rpct(succ, n)
    k = len(rt)
    notes = [f"إجمالي <b>{n:,}</b> مكالمة، نجح منها <b>{succ:,}</b> (<b>{rate}%</b>) على <b>{k}</b> محصل بمتوسط <b>{n / k:.0f}</b> مكالمة للمحصل."]
    if k >= 2:
        pool = rt[rt["calls"] >= max(10, 0.25 * rt["calls"].median())]
        pool = pool if len(pool) >= 2 else rt
        hi = pool.sort_values("rate", ascending=False).iloc[0]
        lo = pool.sort_values("rate").iloc[0]
        notes.append(f"أعلى نسبة نجاح: <b>{esc(hi['_coll'])}</b> ({hi['rate']:.1f}%) — وأقل نسبة: <b>{esc(lo['_coll'])}</b> ({lo['rate']:.1f}%)، بفرق <b>{hi['rate'] - lo['rate']:.1f}</b> نقطة.")
        below = pool[pool["rate"] < rate - 5].sort_values("rate")
        if len(below):
            names = " ، ".join(esc(x) for x in below["_coll"].head(5))
            more = f" و{len(below) - 5} آخرين" if len(below) > 5 else ""
            notes.append(f"تحت المتوسط العام ({rate}%) بأكتر من 5 نقاط: <b>{names}</b>{more}.")
        hn = pool.sort_values("noans_pct", ascending=False).iloc[0]
        notes.append(f"أعلى نسبة عدم رد (لا يرد / مغلق): <b>{esc(hn['_coll'])}</b> ({hn['noans_pct']:.1f}%) — المتوسط العام <b>{rpct(rt['noans'].sum(), n)}%</b>.")
        mx = rt.sort_values("calls", ascending=False).iloc[0]
        mn = rt.sort_values("calls").iloc[0]
        notes.append(f"أكتر محصل مكالمات: <b>{esc(mx['_coll'])}</b> ({int(mx['calls']):,}) وأقلهم: <b>{esc(mn['_coll'])}</b> ({int(mn['calls']):,}).")
    if hh is not None and len(hh):
        h = hh[hh["calls"] >= max(10, 0.15 * hh["calls"].max())].copy()
        if len(h) >= 2:
            h["r"] = h["succ"] / h["calls"] * 100
            pk, bh, wh = hh["calls"].idxmax(), h["r"].idxmax(), h["r"].idxmin()
            notes.append(f"أعلى ضغط مكالمات الساعة <b>{int(pk)}:00</b> ({int(hh.loc[pk, 'calls']):,} مكالمة)، وأعلى نسبة نجاح الساعة <b>{int(bh)}:00</b> ({h.loc[bh, 'r']:.1f}%) وأقلها الساعة <b>{int(wh)}:00</b> ({h.loc[wh, 'r']:.1f}%).")
    if "_sub" in w.columns and (w["_sub"] != BLANK_LABEL).any():
        vc = w.loc[w["_sub"] != BLANK_LABEL, "_sub"].value_counts()
        notes.append(f"أكتر حالة مسجّلة: <b>{esc(vc.index[0])}</b> ({rpct(vc.iloc[0], n)}% من المكالمات).")
    if w["_date"].nunique() > 1:
        dd = w.groupby("_date").size()
        notes.append(f"أكتر يوم نشاط: <b>{dd.idxmax():%Y-%m-%d}</b> ({int(dd.max()):,} مكالمة)، وأقله <b>{dd.idxmin():%Y-%m-%d}</b> ({int(dd.min()):,}).")
    return notes


_TOKENS = ("primary", "secondary", "accent", "sky", "violet", "good", "warn", "bad", "gray", "bg", "card", "ink", "muted", "line", "tint", "side", "on")


def export_html(doc):
    """ملف HTML المتحمّل: الأشكال الفاتحة بتاخد ألوان الشكل المختار، والليلي بيتصدّر فاتح عشان الطباعة والإرسال"""
    base = {"on": "#FFFFFF", **list(THEMES.values())[0]}
    if _T["dark"]:
        pairs = {_T[k]: base[k] for k in _TOKENS}
    else:
        pairs = {"#0B2A6B": PRIMARY, "#101B3B": INK, "#56608A": MUTED, "#D9DFEC": LINE, "#E6EAF4": _T["tint"], "#F4F6FB": BG}
    low = {k.lower(): v for k, v in pairs.items()}
    doc = re.sub("|".join(map(re.escape, low)), lambda m: low[m.group(0).lower()], doc, flags=re.I)
    if _T["dark"]:   # الألوان الشفافة
        rg = {_rgba(k, "")[:-1]: _rgba(v, "")[:-1] for k, v in pairs.items()}
        doc = re.sub("|".join(map(re.escape, rg)), lambda m: rg[m.group(0)], doc)
    return doc


def build_report_html(title, sub, kpis, charts, P, notes=None, wide=None):
    """صفحة HTML واحدة جاهزة للإرسال (شغالة بدون نت: مكتبة الرسم مضمّنة)"""
    import html as _h
    from plotly.offline import get_plotlyjs
    k = "".join(
        f'<div class="k"><div class="kl">{_h.escape(i["label"])}</div>'
        f'<div class="kv"><bdi>{_h.escape(str(i["value"]))}</bdi></div></div>' for i in kpis)
    ch = "".join(
        f'<section class="c {(wide or {}).get(t, "")}"><h3>{_h.escape(t)}</h3>'
        + f_.to_html(full_html=False, include_plotlyjs=False, config={"displayModeBar": False, "responsive": True})
        + "</section>" for t, f_ in charts)
    nb = ""
    if notes:
        nb = '<section class="c nb"><h3>ملاحظات</h3><ul>' + "".join(f"<li>{_bidi(x)}</li>" for x in notes) + "</ul></section>"
    css = """
    *{box-sizing:border-box} body{margin:0;background:#F4F6FB;font-family:'IBM Plex Sans Arabic',Tajawal,'Segoe UI',Tahoma,sans-serif;color:#101B3B}
    .wrap{max-width:1320px;margin:0 auto;padding:22px}
    .ban{background:__GRAD__;color:#fff;border-radius:10px;padding:18px 24px;display:flex;align-items:center;gap:18px}
    .ban img{width:64px;height:64px;object-fit:contain;background:#fff;border-radius:8px;padding:3px;flex-shrink:0}
    .ban{position:relative;overflow:hidden}.ban .wm{position:absolute;left:34%;top:-62%;height:230%;color:#fff;opacity:.09;pointer-events:none}
    .ban h1{margin:0;font-size:24px;line-height:1.4} .ban p{margin:2px 0 0;opacity:.88}
    .ks{display:grid;grid-template-columns:__KC__;gap:1px;background:#D9DFEC;border:1px solid #D9DFEC;border-radius:10px;overflow:hidden;margin:16px 0}
    .k{background:#fff;padding:16px 20px}
    .kl{color:#56608A;font-size:14px}.kv{font-size:30px;font-weight:700;line-height:1.35;font-variant-numeric:tabular-nums}
    .grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}
    .c{background:#fff;border:1px solid #D9DFEC;border-radius:10px;padding:16px 18px;overflow:hidden;break-inside:avoid}
    .c h3{margin:0 0 8px;font-size:16px}.grid .w{grid-column:1/-1}
    .c .plotly-graph-div,#js-plotly-tester{direction:ltr}
    .nb{margin-top:16px}.nb ul{list-style:none;margin:0;padding:0}.nb li{padding:9px 0;border-top:1px solid #D9DFEC;line-height:1.8}
    .nb li:first-child{border-top:none}.nb b,bdi{unicode-bidi:isolate}
    .ft{text-align:center;color:#56608A;font-size:13px;margin-top:18px}
    @media(max-width:900px){.wrap{padding:12px}.grid{grid-template-columns:minmax(0,1fr)}}
    @media(max-width:700px){.gs{overflow-x:auto}.gs .plotly-graph-div{min-width:660px}}
    @media(max-width:560px){.ks{grid-template-columns:1fr 1fr}.k{padding:12px 14px}.kv{font-size:22px}.k:last-child:nth-child(odd){grid-column:1/-1}}
    @media print{body{background:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    """.replace("__GRAD__", P["grad"]).replace("__KC__", "repeat(3,1fr)" if len(kpis) == 6 else "repeat(auto-fit,minmax(178px,1fr))")
    return (
        '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width, initial-scale=1">'
        f"<title>{_h.escape(title)}</title>"
        '<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;600;700&display=swap" rel="stylesheet">'
        f"<style>{css}</style><script>{get_plotlyjs()}</script></head><body><div class=\"wrap\">"
        f'<div class="ban">{_mark("wm")}<img src="data:image/png;base64,{EJADA_LOGO_B64}" alt="إجادة"/><div><h1>{_h.escape(title)}</h1><p>{_h.escape(sub)}</p></div></div>'
        f'<div class="ks">{k}</div><div class="grid">{ch}</div>{nb}'
        f'<div class="ft">تم الإنشاء بواسطة لوحة متابعة التحصيل، شركة إجادة {_ltr(f"{datetime.today():%Y-%m-%d}")}</div>'
        "</div></body></html>"
    )


def tab_report(w):
    explain("صفحة واحدة مجمّعة زي Power BI: مؤشرات + 4 رسومات. صوّرها مباشرة أو حمّلها كملف HTML واحد وابعته. "
            "الفترة بتتحدد من (فلاتر) فوق.")
    d0, d1 = w["_date"].min(), w["_date"].max()
    period = f"من {_ltr(f'{d0:%Y-%m-%d}')} إلى {_ltr(f'{d1:%Y-%m-%d}')}" if pd.notna(d0) and pd.notna(d1) else ""
    with st.expander("إعدادات التقرير", expanded=False):
        c1, c2, c3 = st.columns([2.4, 1.6, 1.2])
        title = c1.text_input("عنوان التقرير", value="تقرير النشاط", key="rp_title")
        company = c2.text_input("اسم الشركة (اختياري)", value="", key="rp_company")
        show_notes = c3.checkbox("إظهار الملاحظات", value=True, key="rp_notes")
    P = REPORT_PAL["أزرق"]

    n = len(w)
    succ = int(w["_succ"].sum())
    g = w.groupby("_coll")
    rt = pd.DataFrame({"calls": g.size(), "succ": g["_succ"].sum().astype(int), "noans": g["_nocontact"].sum().astype(int)}).reset_index()
    rt["rate"] = rt["succ"] / rt["calls"] * 100
    rt["noans_pct"] = rt["noans"] / rt["calls"] * 100

    _dd = w.dropna(subset=["_date"]).groupby("_date")["_succ"].agg(["size", "sum"])   # خط الاتجاه اليومي
    kpis = [
        dict(label="إجمالي المكالمات", value=f"{n:,}", sub=f"<b>{n / max(1, len(_dd)):,.0f}</b> في اليوم", spark=_spark_vals(_dd["size"]), color=P["mid"]),
        dict(label="المكالمات الناجحة", value=f"{succ:,}", sub=f"<b>{succ / max(1, len(_dd)):,.0f}</b> في اليوم", spark=_spark_vals(_dd["sum"]), color=GOOD),
        dict(label="نسبة النجاح", value=f"{rpct(succ, n)}%", sub="من إجمالي المكالمات", bar=rpct(succ, n), color=GOOD),
        dict(label="عدد المحصلين", value=str(len(rt)), sub=f"<b>{n / max(1, len(rt)):,.0f}</b> مكالمة للمحصل", color=P["mid"]),
    ]

    # ---- الرسومات ----
    _h = _row_h(len(rt)) + 40
    f1 = part_hbar(rt, "_coll", "calls", "succ", "إجمالي المكالمات", "المكالمات الناجحة", h=_h)

    dh = w.dropna(subset=["_hour"])
    hh = dh.groupby("_hour").agg(calls=("_succ", "size"), succ=("_succ", "sum"))
    if len(hh):
        hh = hh.reindex(range(int(hh.index.min()), int(hh.index.max()) + 1)).fillna(0)
    f2 = go.Figure()
    f2.add_bar(x=[f"{int(h)}:00" for h in hh.index], y=hh["calls"], name="إجمالي المكالمات", marker=dict(color=P["light"]),
               text=[int(v) for v in hh["calls"]], textposition="outside", cliponaxis=False)
    f2.add_bar(x=[f"{int(h)}:00" for h in hh.index], y=hh["succ"], name="المكالمات الناجحة", marker=dict(color=P["dark"]),
               text=[int(v) for v in hh["succ"]], textposition="inside", insidetextanchor="end", textangle=0, textfont=dict(color=ON))
    f2 = vbar_clean(f2, hh["calls"].max() if len(hh) else 1, _h, legend=True)
    f2.update_xaxes(type="category")
    f2.update_layout(barmode="overlay", bargap=0.24, legend=dict(y=-0.1, traceorder="reversed"))

    dn = rt.sort_values("noans", ascending=True)
    f3 = go.Figure(go.Bar(
        x=dn["noans"], y=dn["_coll"], orientation="h", marker=dict(color=P["dark"]),
        text=[f"{int(a)} ({b:.1f}%)" for a, b in zip(dn["noans"], dn["noans_pct"])], textposition="outside", cliponaxis=False,
        hovertemplate="%{y}<br>%{x} إفادة<extra></extra>"))
    f3 = rtl_bars(style(f3, _row_h(len(dn)), legend=False), dn["noans"].max(), 1.6)

    dr = rt.sort_values("rate", ascending=True)
    f4 = go.Figure(go.Bar(
        x=dr["rate"], y=dr["_coll"], orientation="h", marker=dict(color=P["mid"]),
        text=[f"{v:.1f}%" for v in dr["rate"]], textposition="outside", cliponaxis=False,
        hovertemplate="%{y}<br>%{x:.1f}%<extra></extra>"))
    f4 = rtl_bars(style(f4, _row_h(len(dr)), legend=False), 100, 1.12)

    charts = [
        ("المكالمات لكل محصل: الناجحة من الإجمالي", f1),
        ("المكالمات ساعة بساعة", f2),
        ("إفادات عدم الرد (لا يرد / مغلق) ونسبتها من المكالمات", f3),
        ("نسبة نجاح كل محصل", f4),
    ]

    notes = activity_notes(w, rt, hh) if show_notes else None

    # ---- العرض: كانفس واحد ----
    canvas = _box("report_canvas")
    with canvas:
        sub = "، ".join(x for x in (company.strip(), who_txt(st.session_state.get("dash_act_colls")), period) if x)
        _logo_banner(title, sub, f"{n:,} مكالمة", P["grad"])
        kpi_row(kpis)
        r1a, r1b = st.columns(2)
        with r1a, card(charts[0][0]):
            show(f1)
        with r1b, card(charts[1][0]):
            show(f2)
        r2a, r2b = st.columns(2)
        with r2a, card(charts[2][0]):
            show(f3)
        with r2b, card(charts[3][0]):
            show(f4)
        if notes:
            with card("ملاحظات"):
                notes_list(notes)
    html_doc = build_report_html(title, sub, kpis, charts, P, notes)
    st.download_button("تحميل التقرير كصفحة HTML (للإرسال)", data=export_html(html_doc).encode("utf-8"),
                       file_name=f"EJADA_activity_report_{datetime.today():%Y-%m-%d}.html", mime="text/html",
                       key="rp_html", type="primary", **_DL, **_W)


STATE_LEVELS = (("Sub State", "_sub"), ("Main State", "_main"), ("Final State", "_final"))
_PALETTE = [SECONDARY, ACCENT, VIOLET, WARN, GOOD, BAD, GRAY]


def tab_states(w):
    avail = [(lab, col) for lab, col in STATE_LEVELS if col in w.columns and (w[col] != BLANK_LABEL).any()]
    if not avail:
        st.info("مفيش عمود حالة (Sub State / Main State / Final State) في الملف.")
        return
    explain("الحالات اللي المحصلين سجّلوها على المكالمات، مرتبة بالأكتر تكرارًا.")
    col = avail[0][1]
    if len(avail) > 1:
        col = dict(avail)[st.radio("المستوى", [a[0] for a in avail], horizontal=True, key="act_state_level")]
    n = len(w)
    g = w.groupby(col)
    t = pd.DataFrame({
        "عدد المكالمات": g.size(),
        "ناجحة": g["_succ"].sum(),
        "وصول فعلي %": (1 - g["_nocontact"].mean()) * 100,
    }).reset_index().rename(columns={col: "الحالة"})
    t["النسبة %"] = t["عدد المكالمات"] / n * 100
    t["نسبة النجاح %"] = t["ناجحة"] / t["عدد المكالمات"] * 100
    t = t.sort_values("عدد المكالمات", ascending=False).reset_index(drop=True)
    t = t[["الحالة", "عدد المكالمات", "النسبة %", "ناجحة", "نسبة النجاح %", "وصول فعلي %"]].round(2)
    real = t[t["الحالة"] != BLANK_LABEL].reset_index(drop=True)
    nostate = int((w[col] == BLANK_LABEL).sum())

    mx = min(20, len(real))
    n_show = st.slider("عدد الحالات المعروضة", 3, mx, min(10, mx), key="act_state_n") if mx > 3 else mx
    dd = real.head(n_show).iloc[::-1]
    fig = go.Figure(go.Bar(
        x=dd["عدد المكالمات"], y=dd["الحالة"], orientation="h",
        marker=dict(color=[PRIMARY if i == len(dd) - 1 else _rgba(SECONDARY, .8) for i in range(len(dd))]),
        text=[f"{int(c):,} ({p:.1f}%)" for c, p in zip(dd["عدد المكالمات"], dd["النسبة %"])],
        textposition="outside", cliponaxis=False, hovertemplate="%{y}<br>%{x:,} مكالمة<extra></extra>",
    ))
    fig = rtl_bars(style(fig, _row_h(len(dd)), legend=False), dd["عدد المكالمات"].max(), 1.35)
    with card("أكتر الحالات تكرارًا"):
        show(fig)
    if nostate:
        st.caption(f"{nostate:,} مكالمة ({rpct(nostate, n)}%) من غير حالة.")

    sec("تفاصيل كل حالة")
    df_view(t, height=min(520, 60 + 36 * len(t)), progress_cols={"النسبة %": 100, "نسبة النجاح %": 100, "وصول فعلي %": 100})

    cross = pd.crosstab(w["_coll"], w[col])
    cross = cross[[c for c in (list(real["الحالة"]) + ([BLANK_LABEL] if nostate else [])) if c in cross.columns]]
    cx = cross.reset_index().rename(columns={"_coll": "المحصل"})
    with st.expander("المحصل × الحالة (مين سجّل إيه)"):
        df_view(cx, height=min(420, 60 + 36 * len(cx)))
    download_btn("تحميل تحليل الحالات Excel", {"الحالات": t, "المحصل × الحالة": cx},
                 f"EJADA_activity_states_{datetime.today():%Y-%m-%d}.xlsx", "act_states_dl", primary=False)


# ---------- مصداقية الإفادات (إفادات متسجلة من غير مكالمة؟) ----------
FK_MIN = 30   # أقل عدد إفادات عشان المحصل يدخل في الترتيب


def note_signals(w, sec=30):
    """بيعلّم على الإفادات اللي وقتها أو نصها مش منطقي. لازم يتحسب قبل الفلاتر عشان ترتيب الوقت يفضل كامل.
    _fk: 2 = مشتبه فيها، 1 = فيها ملاحظة بسيطة، _fk_run رقم السلسلة، _fk_n عدد إفادات السلسلة"""
    d = w[["_coll", "_dt", "_date", "_acc", "_debtor", "_notes", "_nocontact", "_nlab"]].copy()
    d["_clm"] = w["_claim"]
    d["_who"] = d["_debtor"].where(d["_debtor"] != "", d["_acc"])
    d["_txt"] = d["_notes"].map(norm_ar)
    d = d[d["_dt"].notna()].sort_values(["_coll", "_dt"], kind="stable")
    g = d.groupby(["_coll", "_date"], sort=False)
    gap = g["_dt"].diff().dt.total_seconds()
    other = (d["_who"] != g["_who"].shift()) & (d["_who"] != "")   # نفس العميل بأكتر من مطالبة = طبيعي
    minute = len(d) > 0 and (d["_dt"].dt.second == 0).mean() > 0.95   # الوقت متسجل بالدقيقة من غير ثواني
    if minute:
        many = d.groupby(["_coll", "_dt"])["_who"].transform("nunique") >= 3
        fast = (gap == 0) & other & many
    else:
        fast = (gap <= sec) & other
    # سلسلة = إفادات ورا بعض، كل واحدة بعد اللي قبلها بثواني ولعميل مختلف
    run = (~fast).cumsum()
    size = run.map(run.value_counts())
    d["_gap"], d["_fast"] = gap, fast
    d["_chain"] = size >= 3
    d["_fk_run"], d["_fk_n"] = run.where(d["_chain"], 0), size.where(d["_chain"], 0)
    talk = ~d["_nocontact"] & (d["_txt"].str.len() >= 12)   # "لا يرد" طبيعي تتكرر، الكلام مع العميل لأ
    d["_copy"] = talk & (d.groupby(["_coll", "_date", "_txt"])["_who"].transform("nunique") >= 5)
    d["_rep"] = (d["_who"] != "") & (d["_txt"] != "") & (d.groupby(["_coll", "_date", "_who", "_clm", "_txt"])["_txt"].transform("size") >= 3)
    # المشتبه فيه لازم يبقى فيه سرعة: سلسلة، أو إفادة سريعة ونصها منسوخ. النص أو التكرار لوحدهم للعلم بس
    d["_fk"] = np.where(d["_chain"] | (d["_fast"] & d["_copy"]), 2, np.where(d["_fast"] | d["_copy"] | d["_rep"], 1, 0))
    names = [("_chain", "ورا بعض في ثواني"), ("_copy", "نص منسوخ"), ("_rep", "مكررة لنفس العميل")]
    d["_why"] = ["، ".join(n for (c, n), v in zip(names, r) if v) or ("سريعة" if f else "")
                 for r, f in zip(d[[c for c, _n in names]].values, d["_fast"])]
    cols = {"_gap": np.nan, "_fast": False, "_chain": False, "_copy": False, "_rep": False, "_fk": 0, "_fk_run": 0, "_fk_n": 0, "_why": ""}
    out = w.copy()
    for c, dv in cols.items():
        out[c] = d[c].reindex(w.index).fillna(dv) if c != "_gap" else d[c].reindex(w.index)
    for c in ("_fast", "_chain", "_copy", "_rep"):
        out[c] = out[c].astype(bool)
    out.attrs["minute"] = bool(minute)
    return out


def note_trust_table(w):
    g = w.assign(_sus=w["_fk"] >= 2).groupby("_coll")
    t = pd.DataFrame({
        "الإفادات": g.size(), "مشتبه فيها": g["_sus"].sum(), "نسبة الاشتباه %": g["_sus"].mean() * 100,
        "ورا بعض في ثواني": g["_chain"].sum(), "أطول سلسلة": g["_fk_n"].max(), "نص منسوخ": g["_copy"].sum(),
        "مكررة لنفس العميل": g["_rep"].sum(), "الوسيط بين الإفادات (د)": g["_gap"].median() / 60,
    }).reset_index().rename(columns={"_coll": "المحصل"})
    t["_few"] = t["الإفادات"] < FK_MIN
    t = t.sort_values(["_few", "نسبة الاشتباه %", "مشتبه فيها"], ascending=[True, False, False]).reset_index(drop=True)
    return t.round({"نسبة الاشتباه %": 1, "الوسيط بين الإفادات (د)": 1})


def note_chains(w):
    """كل سلسلة في صف: المحصل، اليوم، من الساعة كام لكام، وعدد العملاء"""
    c = w[w["_chain"]]
    if c.empty:
        return pd.DataFrame()
    g = c.groupby(["_coll", "_date", "_fk_run"])
    t = g.agg(a=("_dt", "min"), b=("_dt", "max"), n=("_dt", "size"), note=("_notes", lambda x: x.value_counts().index[0]), k=("_notes", "nunique")).reset_index()
    t["s"] = (t["b"] - t["a"]).dt.total_seconds()
    t = t.sort_values(["n", "s"], ascending=[False, True]).reset_index(drop=True)
    return pd.DataFrame({"المحصل": t["_coll"], "التاريخ": t["_date"].dt.strftime("%Y-%m-%d"), "من": t["a"].dt.strftime("%H:%M:%S"), "إلى": t["b"].dt.strftime("%H:%M:%S"),
                         "عدد الإفادات": t["n"], "المدة كلها (ث)": t["s"].astype(int), "ثانية لكل إفادة": (t["s"] / (t["n"] - 1)).round(0).astype(int),
                         "أكتر إفادة اتكررت": t["note"], "إفادات مختلفة": t["k"]})


def tab_trust(w, lim):
    if not w["_dt"].notna().any() or (w["_dt"].dropna().dt.normalize() == w["_dt"].dropna()).all():
        st.info("الملف مفيهوش ساعة تسجيل الإفادة، وده أساس الحساب. استخدم شيت فيه عمود Created on بالوقت.")
        return
    explain("مين بيسجّل إفادات بسرعة أو بنص متكرر بشكل ما ينفعش يحصل مع مكالمات فعلية. مرتبين من الأعلى في نسبة الاشتباه.")
    c1, _c2 = st.columns([1.3, 2])
    c1.selectbox("الإفادة سريعة لو جت بعد اللي قبلها بـ", [10, 15, 20, 30, 45, 60, 90], index=3, format_func=lambda v: f"{v} ثانية أو أقل", key="act_fk_sec")
    if w.attrs.get("minute"):
        st.caption("الوقت في الملف بالدقيقة من غير ثواني، فالحساب بقى على 3 عملاء مختلفين أو أكتر في نفس الدقيقة، ومش بيتأثر بالاختيار اللي فوق.")
    t = note_trust_table(w)
    rank = t[~t["_few"]]
    n, sus = len(w), int((w["_fk"] >= 2).sum())
    team = rpct(sus, n)
    ch = note_chains(w)
    top = rank.iloc[0] if len(rank) and rank.iloc[0]["مشتبه فيها"] > 0 else None
    k = [dict(label="إفادات مشتبه فيها", value=f"{sus:,}", sub=f"<b>{team}%</b> من <b>{n:,}</b> إفادة", bar=team, color=SECONDARY)]
    if top is not None:
        import html as _h
        k.insert(0, dict(label="الأكثر اشتباهًا", value=_h.escape(str(top["المحصل"])), text=True, color=BAD,
                         sub=f"<b>{top['نسبة الاشتباه %']:.1f}%</b> من إفاداته، <b>{int(top['مشتبه فيها']):,}</b> إفادة"))
    if len(ch):
        b = ch.iloc[0]
        k.append(dict(label="أطول سلسلة ورا بعض", value=f"{int(b['عدد الإفادات'])} إفادة", text=True, sub=(f"في <b>{int(b['المدة كلها (ث)']):,}</b> ثانية، " if b["المدة كلها (ث)"] else "في نفس الدقيقة، ") + str(b["المحصل"]), color=SECONDARY))
    kpi_row(k)
    st.warning("ده مؤشر للمراجعة مش إثبات. ممكن المحصل يكون عمل المكالمات فعلًا وسجّل الإفادات كلها مرة واحدة بعدها. راجع عينة من السنترال أو التسجيلات قبل أي قرار.")
    if not sus:
        st.info("مفيش إفادات مشتبه فيها بالإعداد ده.")
    else:
        l, r = st.columns(2)
        d = (rank if len(rank) else t).head(15).iloc[::-1]
        fig = go.Figure(go.Bar(x=d["نسبة الاشتباه %"], y=d["المحصل"], orientation="h",
                               marker=dict(color=[BAD if v >= max(10, 2 * team) else SECONDARY for v in d["نسبة الاشتباه %"]]),
                               text=[_ltr(f"{v:.1f}% ({int(q):,})") for v, q in zip(d["نسبة الاشتباه %"], d["مشتبه فيها"])], textposition="outside", cliponaxis=False,
                               hovertemplate="%{y}: %{x:.1f}%<extra></extra>"))
        with l, card("نسبة الإفادات المشتبه فيها لكل محصل"):
            show(rtl_bars(style(fig, _row_h(len(d)), legend=False), d["نسبة الاشتباه %"].max(), 1.6 if _is_phone() else 1.35), "act_fk_rate")
            st.caption(f"الأحمر = ضعف متوسط الفريق ({team}%) أو أكتر.")
        hh = w[w["_fk"] >= 2].groupby("_hour").size()
        hh = hh.reindex(range(int(w["_hour"].min()), int(w["_hour"].max()) + 1), fill_value=0)
        f2 = go.Figure(go.Bar(x=[f"{int(h)}:00" for h in hh.index], y=hh.values, marker=dict(color=SECONDARY), text=[f"{v:,}" if v else "" for v in hh.values],
                              textposition="outside", cliponaxis=False, hovertemplate="%{x}<br>%{y:,} إفادة<extra></extra>"))
        f2 = vbar_clean(f2, hh.max(), _row_h(len(d)))
        f2.update_xaxes(type="category")
        with r, card("بتحصل الساعة كام؟"):
            show(f2, "act_fk_hour")
            st.caption("لو متجمعة في آخر الدوام، راجعها الأول: ممكن تكون تسجيل متأخر لمكالمات حصلت، أو تكميل عدد.")
    sec_tbl = t.drop(columns="_few")
    sec("ترتيب المحصلين")
    df_view(sec_tbl.assign(**{"الوسيط بين الإفادات (د)": sec_tbl["الوسيط بين الإفادات (د)"].map(lambda v: "" if pd.isna(v) else f"{v:.1f}")}), height=min(560, 60 + 36 * len(t)), progress_cols={"نسبة الاشتباه %": 100})
    few = t[t["_few"]]["المحصل"].tolist()
    if few:
        st.caption(f"أقل من {FK_MIN} إفادة، فمش داخلين في الترتيب: " + "، ".join(few[:8]) + ("..." if len(few) > 8 else "."))
    if len(ch):
        sec("السلاسل: إفادات اتسجلت ورا بعض في ثواني", f"{len(ch):,} سلسلة")
        df_view(ch, height=400)
    s = w[w["_fk"] >= 2].sort_values(["_coll", "_dt"])
    det = pd.DataFrame({"المحصل": s["_coll"], "التاريخ": s["_dt"].dt.strftime("%Y-%m-%d %H:%M:%S"), "بعد اللي قبلها بـ (ث)": s["_gap"].map(lambda v: "" if pd.isna(v) else f"{v:,.0f}"),
                        "رقم الحساب": s["_acc"], "المدين": s["_debtor"], "الإفادة": s["_notes"], "الحالة المسجّلة": s["_state_show"], "السبب": s["_why"]}).reset_index(drop=True)
    if len(det):
        with st.expander(f"كل الإفادات المشتبه فيها ({len(det):,})"):
            df_view(det, height=420)
    with st.expander("بتتحسب إزاي؟"):
        notes_list([
            f"<b>ورا بعض في ثواني</b>: 3 إفادات أو أكتر لعملاء مختلفين، كل واحدة بعد اللي قبلها بـ <b>{lim}</b> ثانية أو أقل. دي لوحدها كفاية للاشتباه.",
            "<b>نص منسوخ</b>: نفس الإفادة بالحرف لـ 5 عملاء أو أكتر في نفس اليوم، وفيها كلام مع العميل. إفادات زي (لا يرد) و(مغلق) مش محسوبة.",
            "<b>مكررة لنفس العميل</b>: نفس الإفادة لنفس العميل ونفس المطالبة 3 مرات أو أكتر في اليوم.",
            "النص المنسوخ أو التكرار لوحدهم مش اشتباه، ظاهرين في الجدول للعلم بس. النص المنسوخ بيتحسب لو الإفادة كمان سريعة.",
            "نفس العميل اللي عليه أكتر من مطالبة واتسجلت إفاداته ورا بعض، مش محسوب.",
        ])
    download_btn("تحميل مراجعة الإفادات Excel", {"ترتيب المحصلين": sec_tbl, "السلاسل": ch, "الإفادات المشتبه فيها": det},
                 f"EJADA_activity_review_{datetime.today():%Y-%m-%d}.xlsx", "act_fk_dl", primary=False)


def state_group(v):
    """معنى الحالة الفرعية: وعد / رفض / كلام / مفيش رد. فاضي = مش بتتراجع (سدد، إعفاء، واتساب...)"""
    t = norm_ar(v)
    has = lambda *k: any(norm_ar(x) in t for x in k)
    if has("واتس", "رساله", "sms"):   # رسالة مش مكالمة، فمينفعش نقارنها برد العميل
        return ""
    if "جدول" in t and has("مقفل", "مغلق"):   # جدولة خلصت
        return ""
    if has("لا يرد", "لايرد", "لم يرد", "مغلق", "غير متاح", "لم يتم الوصول"):
        return "مفيش رد"
    if has("رافض", "رفض"):
        return "رفض"
    if has("واعد", "وعد", "جدوله"):
        return "وعد"
    if has("تم الاتصال", "تم التواصل", "تم ابلاغ", "متجاوب"):
        return "كلام"
    return ""


_CS_KEYS = [("رقم الحساب", "_acc", ["Customer Account Number", "Account Number", "Account ID", "Account", "رقم الحساب"], ["account number", "رقم الحساب"]),
            ("رقم المطالبة", "_claim", ["Claim", "Claims", "Claim Number", "رقم المطالبة"], ["رقم المطالبه", "claim number"]),
            ("المدين", "_debtor", ["Debitor", "Debtor", "المدين"], ["debitor", "debtor", "مدين"])]


def match_key(pf, w):
    """العمود المشترك بين الملفين. بيرجع (الاسم، عمود المحفظة، عمود النشاط، نسبة التطابق)"""
    best = None
    for name, ac, ex, ct in _CS_KEYS:
        c = pick(pf, ex, ct)
        if not c:
            continue
        k, have = pf[c].map(norm_id), set(w[ac]) - {""}
        r = float(k.isin(have).mean()) if have else 0.0
        if best is None or r > best[3] * 1.25 + 0.02:   # الأولوية لرقم الحساب إلا لو غيره أوضح بكتير
            best = (name, c, ac, r)
    return best


def activity_page():
    inject_css()
    with _ctrl_box():
        c_up, c_set, c_exc = _cols([3.2, 1.1, 1.1])
        files = c_up.file_uploader("ارفع ملف/ملفات النشاط (Excel / CSV)", type=["xlsx", "xls", "csv"],
                                 accept_multiple_files=True, key="dash_act_files")
        if not files:
            empty_state("ارفع شيت النشاط", "هيتم استبعاد (Archive / PIM / Missing Documents / Hold) تلقائيًا وتحليل أداء المحصلين فقط")
            return
        frames = []
        for f in files:
            try:
                d, sh = load_table(f.getvalue(), f.name, ACT_KW)
                d["__المصدر__"] = f.name
                frames.append(d)
            except Exception as e:
                st.error(f"تعذر قراءة {f.name}: {e}")
        if not frames:
            return
        raw = pd.concat(frames, ignore_index=True, sort=False)

        # ---- ربط الأعمدة ----
        auto = {k: pick(raw, ex, ct, exc) for k, _, ex, ct, exc in ACT_FIELDS}
        if not auto["collector"]:
            auto["collector"] = pick(raw, ["Created by"], ["created by"])
        with _pop(c_set, "إعدادات الملف"):
            st.markdown("**الأعمدة المكتشفة** (عدّلها لو في غلط)")
            opts = ["— لا يوجد —"] + [c for c in raw.columns if c != "__المصدر__"]
            cols3 = st.columns(3)
            colmap = {}
            for i, (k, label, *_r) in enumerate(ACT_FIELDS):
                idx = opts.index(auto[k]) if auto[k] in opts else 0
                v = cols3[i % 3].selectbox(label, opts, index=idx, key=f"dash_act_map_{k}")
                colmap[k] = None if v == "— لا يوجد —" else v
            st.markdown("**الاستبعاد**")
            port_cols = [colmap["portfolio"]] if colmap["portfolio"] else []
            names_sel, extra, req = exclusion_ui(raw, port_cols, colmap["collector"], "dash_act", boxed=False)
        if not colmap["collector"] or not colmap["notes"]:
            st.error("لازم يكون في عمود المحصل وعمود الإفادة (Notes) — اضبطهم من (إعدادات الملف).")
            return
        kept, excluded, rep = apply_exclusions(raw, port_cols, colmap["collector"], names_sel, extra, req)
        _sum_slot = st.container()
        with _sum_slot:
            exclusion_summary(len(raw), len(kept), rep, c_exc)
        if kept.empty:
            st.warning("مفيش صفوف بعد الاستبعاد.")
            return

        w = prepare_activity(kept, colmap)
        if w["_seconds_fix"].any():
            st.caption("مدة المكالمة بدت بالثواني فتم تحويلها لدقايق.")

        w = note_signals(w, st.session_state.get("act_fk_sec", 30))   # قبل الفلاتر عشان ترتيب الوقت يفضل كامل
        # ---- فلاتر ----
        colls, _sub_opts = sorted(w["_coll"].unique()), sorted(w["_sub"].unique())   # قبل فلتر الفترة عشان الاختيار ما يضيعش
        f1, f2, f3, f4 = st.columns(4)
        if w["_date"].notna().any():
            dmin, dmax = w["_date"].min().date(), w["_date"].max().date()
            rng = f1.date_input("الفترة", value=(dmin, dmax), min_value=dmin, max_value=dmax, key="dash_act_rng")
            if isinstance(rng, (tuple, list)) and len(rng) == 2:
                w = w[(w["_date"] >= pd.Timestamp(rng[0])) & (w["_date"] <= pd.Timestamp(rng[1]))]
        sel_c = f2.multiselect("المحصل", colls, default=[], key="dash_act_colls", placeholder="كل المحصلين")
        if sel_c:
            w = w[w["_coll"].isin(sel_c)]
        if (w["_port"] != "—").any():
            ports = sorted(w["_port"].unique())
            sel_p = f3.multiselect("المحفظة", ports, default=[], key="dash_act_ports", placeholder="كل المحافظ")
            if sel_p:
                w = w[w["_port"].isin(sel_p)]
        if (w["_sub"] != BLANK_LABEL).any():
            sel_s = f4.multiselect("الحالة (Sub State)", _sub_opts, default=[], key="dash_act_subs", placeholder="كل الحالات")
            if sel_s:
                w = w[w["_sub"].isin(sel_s)]
        if w.empty:
            st.warning("لا توجد بيانات بعد الفلاتر.")
            return

    today = datetime.today().date()
    t = collector_table(w)
    t1, t2, t3, t5, t4 = st.tabs(["التقرير", "الحالات (Sub State)", "المحصلين", "سرعة التسجيل", "إجراءات مقترحة"])
    with t1:
        tab_report(w)
    with t2:
        tab_states(w)
    with t3:
        tab_collectors(w, t)
    with t4:
        tab_ideas(w, today)
    with t5:
        tab_trust(w, st.session_state.get("act_fk_sec", 30))


# ============================================================================
#                         ⑩  داشبورد المحفظة
# ============================================================================
PORT_KW = ("sub state", "sales person", "net amount", "follow up", "payment", "claim", "collector", "الحاله")
P_CANDS = {
    "sales": (["Sales Person", "SalesPerson", "Create By", "Created By", "Collector", "المحصل", "المحصّل"], ["sales person", "salesperson", "collector", "محصل"]),
    "sub": (["Sub State", "SubState", "الحالة الفرعية"], ["sub state", "substate", "الحاله الفرعيه"]),
    "due": (["Follow up Due Date", "Follow Up Due Date", "Due Date", "تاريخ المتابعة"], ["follow up due", "followup due", "due date", "تاريخ المتابعه"]),
    "last": (["Follow up Last Date", "Follow Up Last Date", "Followup Last Date", "Last Follow Up", "Last Follow-up",
              "تاريخ آخر متابعة", "تاريخ اخر متابعة", "آخر متابعة"], ["follow up last", "followup last", "last follow", "اخر متابعه"]),
    "net": (["Net Amount", "NetAmount", "صافي المبلغ", "مبلغ المديونية"], ["net amount", "netamount", "صافي"]),
    "pay": (["Payment", "Paid Amount", "المبلغ المدفوع"], ["payment", "paid amount", "المدفوع"]),
    "acc": (["Customer Account Number", "Account Number", "Account ID", "Claim", "رقم الحساب", "رقم المطالبة"], ["account", "claim", "حساب"]),
}
NEGLECT_DEFAULT_STATES = [
    "واعد بالسداد", "تم الاتصال", "تم الاتصال واتساب", "جدولة", "اعفاء بانتظار المستند", "إعفاء بانتظار المستند",
    "إعفاء || بإنتظار المستند", "رافض السداد", "رافض السداد نهائيا", "مسجون", "مسافر", "لا يرد", "لا يرد مع التكرار",
    "لايرد مع التكرار", "مغلق مع التكرار", "تم ابلاغ العميل اتصال", "تم ابلاغ العميل - اتصال",
    "تم ابلاغ العميل واتساب", "تم ابلاغ العميل - واتساب", "تم ابلاغ العميل - واتسب",
]
DISCOUNT_WORDS = ("خصم", "خصوم", "تخفيض")
MUST_POSITIVE = {"جدولة", "سدد كامل المديونية"}
C_NEG, C_ERR, C_BRK, C_STD = WARN, BAD, VIOLET, GOOD


def state_key(v):
    return norm_ar(v)


BLANK_LABEL = "(فاضي — بدون حالة)"
_BLANK_KEYS = {"", "nan", "none", "null", "nat"}


def blank_mask(series):
    """True لأي Sub State فاضي (NaN / نص فاضي / مسافات)"""
    return series.isna() | series.astype(str).map(lambda x: norm_ar(x) in _BLANK_KEYS)


def sub_clean(series):
    """Sub State للعرض: الفاضي بيتكتب (فاضي — بدون حالة)"""
    out = series.astype(str).str.strip()
    return out.mask(blank_mask(series), BLANK_LABEL)


def is_paid_before(v):
    k = norm_ar(v)
    return "مسبق" in k and ("سدد" in k or "سداد" in k)


def neglect_state_mask(df, sub_col, keys, include_blank):
    m = df[sub_col].map(state_key).isin(keys)
    if include_blank:
        m = m | blank_mask(df[sub_col])
    return m


def match_payment_state(value):
    """تصنيف Sub State لحالة سداد/جدولة معروفة (نفس منطق صفحة أخطاء الحالات)"""
    key = state_key(value)
    if not key or key == "nan":
        return None
    disc = any(w_ in key for w_ in DISCOUNT_WORDS)
    closed = "مقفل" in key or "مغلق" in key
    paid = ("سدد" in key or "سداد" in key) and ("مديون" in key or "كامل" in key)
    partial = "جزء" in key or "جزئ" in key
    if "مسبق" in key and ("سدد" in key or "سداد" in key):
        return "مسدد مسبقًا"
    if "جدوله" in key and closed:
        return "جدولة مقفلة بخصم" if disc else "جدولة مقفلة"
    if paid and partial:
        return "سداد جزئي"
    if paid:
        return "سدد كامل المديونية بخصم" if disc else "سدد كامل المديونية"
    if key.startswith("جدوله"):
        return "جدولة"
    return None


def detect_pcols(df):
    return {k: pick(df, ex, ct) for k, (ex, ct) in P_CANDS.items()}


def make_ctx(raw, names_sel, extra, req):
    c = detect_pcols(raw)
    pcols = portfolio_columns(raw)
    kept, excluded, rep = apply_exclusions(raw, pcols, c["sales"], names_sel, extra, req)
    return dict(df=kept, df_all=kept, excluded=excluded, rep=rep, cols=c, n_raw=len(raw), pcols=pcols)


def filter_ctx(ctx):
    """يطبّق فلاتر المحفظة (المحصل / المحفظة / الحالة) على كل التبات"""
    c, df = ctx["cols"], ctx["df_all"]
    g = lambda k: st.session_state.get(k) or []
    if c["sales"]:
        df = filter_by_collector(df, g("pf_f_coll"), c["sales"])
    if ctx["pcols"] and g("pf_f_port"):
        df = df[df[ctx["pcols"][0]].astype(str).str.strip().isin(g("pf_f_port"))]
    if c["sub"] and g("pf_f_sub"):
        df = df[sub_clean(df[c["sub"]]).isin(g("pf_f_sub"))]
    # n_raw بينقص بنفس العدد عشان «المستبعد» يفضل يعني المحافظ المستبعدة بس
    return {**ctx, "df": df, "n_raw": ctx["n_raw"] - (len(ctx["df_all"]) - len(df))}


def portfolio_filters(ctx):
    c, df = ctx["cols"], ctx["df_all"]
    f1, f2, f3 = st.columns(3)
    if c["sales"]:
        f1.multiselect("المحصل", sorted({n for n in _coll_names(df[c["sales"]]).unique() if valid_collector(n)}),
                       default=[], key="pf_f_coll", placeholder="كل المحصلين")
    if ctx["pcols"]:
        f2.multiselect("المحفظة", sorted(df[ctx["pcols"][0]].dropna().astype(str).str.strip().unique()),
                       default=[], key="pf_f_port", placeholder="كل المحافظ")
    if c["sub"]:
        f3.multiselect("الحالة (Sub State)", sorted(sub_clean(df[c["sub"]]).unique()), default=[], key="pf_f_sub", placeholder="كل الحالات")
    out = filter_ctx(ctx)
    if len(out["df"]) != len(df):
        chips([(f"المعروض بعد الفلاتر: {len(out['df']):,} من {len(df):,} حالة", "good")])
    return out


def _missing(c, needs):
    return [label for label, key in needs if not c.get(key)]


def calc_neglect(ctx, today, states_keys, days_thr, include_missing, include_blank=True):
    c, df = ctx["cols"], ctx["df"]
    miss = _missing(c, [("المحصل", "sales"), ("Sub State", "sub"), ("Follow up Due Date", "due"), ("Follow up Last Date", "last")])
    if miss:
        return None, miss
    ts = pd.Timestamp(today)
    w = df[neglect_state_mask(df, c["sub"], states_keys, include_blank)].copy()
    due = to_dt(w[c["due"]])
    w = w[(due.dt.normalize() != ts) | due.isna()].copy()
    last = to_dt(w[c["last"]])
    days = (ts - last.dt.normalize()).dt.days
    cond = days > days_thr
    if include_missing:
        cond = cond | days.isna()
    w = w[cond].copy()
    days = days[cond]
    w["آخر متابعة"] = last[cond].dt.date
    w["فرق_الأيام"] = days
    edges = [days_thr] + [e for e in (14, 30, 60, 90) if e > days_thr] + [10 ** 6]
    labs = [f"{edges[i] + 1}–{edges[i + 1]} يوم" for i in range(len(edges) - 2)] + [f"أكتر من {edges[-2]} يوم"]
    w["شريحة_الإهمال"] = pd.cut(days, edges, labels=labs).astype(object).fillna("بدون متابعة")
    return w.sort_values("فرق_الأيام", ascending=False, na_position="first"), []


def calc_errors(ctx):
    c, df = ctx["cols"], ctx["df"]
    miss = _missing(c, [("Sub State", "sub"), ("Payment", "pay"), ("Net Amount", "net")])
    if miss:
        return None, miss
    sub = df[c["sub"]].astype(str).str.strip()
    cache = {u: match_payment_state(u) for u in sub.unique()}
    matched = sub.map(cache)
    pay = to_num(df[c["pay"]]).fillna(0)
    net = to_num(df[c["net"]]).fillna(0)
    rules = [
        ("Payment صفر مع حالة سداد", matched.isin(MUST_POSITIVE) & (pay == 0)),
        ("Payment صفر مع حالة مسدد مسبقًا", (matched == "مسدد مسبقًا") & (pay == 0)),
        ("Payment > 0 بدون حالة سداد", matched.isna() & (pay > 0)),
        ("متبقي بعد سداد كامل", (matched == "سدد كامل المديونية") & (net >= 50)),
        ("متبقي مع جدولة مقفلة", (matched == "جدولة مقفلة") & (net >= 50)),
        ("Net Amount صفر مع جدولة مقفلة بخصم", (matched == "جدولة مقفلة بخصم") & (net == 0)),
        ("Net Amount صفر مع سداد بخصم", (matched == "سدد كامل المديونية بخصم") & (net == 0)),
    ]
    reason = pd.Series("", index=df.index, dtype=object)
    for name, m_ in rules:
        reason = reason.mask(m_, reason + np.where(reason == "", "", " | ") + name)
    bad = reason != ""
    w = df[bad].copy()
    w["سبب_الخطأ"] = reason[bad]
    return w, []


def calc_promises(ctx, today, kind, standing_mode):
    c, df = ctx["cols"], ctx["df"]
    miss = _missing(c, [("المحصل", "sales"), ("Sub State", "sub"), ("Follow up Due Date", "due")])
    if miss:
        return None, miss
    ts = pd.Timestamp(today)
    key = df[c["sub"]].map(state_key)
    w = df[key.str.contains("واعد", na=False) & key.str.contains("سداد", na=False)].copy()
    due = to_dt(w[c["due"]]).dt.normalize()
    if kind == "standing":
        m_ = (due >= ts) if standing_mode == "from_today" else (due == ts)
        w = w[m_].copy()
        w["أيام_للاستحقاق"] = (due[m_] - ts).dt.days
    else:
        m_ = due < ts
        w = w[m_].copy()
        days = (ts - due[m_]).dt.days
        w["أيام_التأخر"] = days
        w["شريحة_التأخر"] = pd.cut(days, [0, 3, 7, 14, 10 ** 6], labels=["1–3 أيام", "4–7 أيام", "8–14 يوم", "أكتر من 14 يوم"]).astype(object)
    return w, []


def collector_summary(ctx, res):
    c, df = ctx["cols"], ctx["df"]
    sc = c["sales"]
    if not sc:
        return pd.DataFrame()
    base = df.groupby(sc).size().rename("إجمالي الحالات").to_frame()
    if c["net"]:
        base["إجمالي المديونية"] = df.assign(_n=to_num(df[c["net"]]).fillna(0)).groupby(sc)["_n"].sum()
    names = {"neg": "الإهمال", "err": "أخطاء الحالات", "std": "وعود قائمة", "brk": "وعود مكسورة"}
    for k, label in names.items():
        d = res.get(k)
        base[label] = d.groupby(sc).size() if d is not None and len(d) else 0
    base = base.fillna(0)
    for label in names.values():
        base[label] = base[label].astype(int)
    idx = [res[k].index for k in ("neg", "err", "brk") if res.get(k) is not None and len(res[k])]
    if idx:
        problem = df.loc[df.index.isin(np.unique(np.concatenate([i.values for i in idx])))]
        base["حالات بها ملاحظات"] = problem.groupby(sc).size()
    else:
        base["حالات بها ملاحظات"] = 0
    base = base.fillna(0)
    base["حالات بها ملاحظات"] = base["حالات بها ملاحظات"].astype(int)
    base["نسبة الملاحظات %"] = (base["حالات بها ملاحظات"] / base["إجمالي الحالات"] * 100).round(1)
    base = base.reset_index().rename(columns={sc: "المحصل"})
    return base.sort_values("نسبة الملاحظات %", ascending=False)


def _by_collector_bar(w, sc, color, title):
    if w is None or not len(w):
        return
    g = w.groupby(sc).size().rename("n").reset_index().rename(columns={sc: "المحصل"})
    with card(title):
        show(hbar(g, "المحصل", "n", color))


def _tab_source(key, ctx, names_sel, extra, req):
    """اختيار: استخدم ملف المحفظة الرئيسي، أو ارفع ملف مختلف للتبة دي لوحدها"""
    with st.expander("استخدام ملف مختلف للتبة دي فقط (اختياري)", expanded=False):
        f = st.file_uploader("ملف المحفظة لهذه التبة", type=["xlsx", "xls", "csv"], key=f"pf_over_{key}")
    if f is None:
        return ctx
    try:
        raw, _ = load_table(f.getvalue(), f.name, PORT_KW)
    except Exception as e:
        st.error(f"تعذر قراءة الملف: {e}")
        return ctx
    auto = detect_excluded_values(raw, portfolio_columns(raw))
    ctx2 = filter_ctx(make_ctx(raw, list(set(names_sel) | set(auto)), extra, req))
    st.caption(f"التبة دي شغالة على الملف: **{f.name}** ({len(ctx2['df']):,} صف بعد الاستبعاد والفلاتر)")
    return ctx2


def _show_missing(miss, ctx):
    st.error("أعمدة ناقصة في الملف: " + "، ".join(miss))
    with st.expander("الأعمدة الموجودة"):
        st.write(list(ctx["df"].columns))


def _detail_view(w, sc, height=380, extra_filter_key=None):
    if extra_filter_key:
        opts = sorted(w[sc].dropna().astype(str).unique())
        sel = st.multiselect("فلتر الجدول ده بس", opts, default=[], key=extra_filter_key, placeholder="كل المحصلين") if len(opts) > 1 else []
        if sel:
            w = w[w[sc].astype(str).isin(sel)]
    df_view(w.reset_index(drop=True), height=height)
    return w


# ---------- التبويبات ----------
def _level(p):
    return "🔴 عالي" if p >= 50 else ("🟠 متوسط" if p >= 25 else "🟢 كويس")


PORT_GLOSSARY = [
    ("الإهمال", "حالة من الحالات المستهدفة، وتاريخ متابعتها مش النهارده، وآخر متابعة ليها من أكتر من 7 أيام (قابلة للتعديل في تبة الإهمال). الـ(فاضي) بيتحسب حالة مستهدفة."),
    ("أخطاء الحالات", "تعارض بين Sub State وبين Payment أو Net Amount (مثلًا: سدد كامل المديونية ومفيش Payment، أو لسه متبقي مبلغ)."),
    ("الوعد القائم", "حالة (واعد بالسداد) وتاريخ المتابعة بتاعها النهارده."),
    ("الوعد المكسور", "حالة (واعد بالسداد) وتاريخ المتابعة بتاعها عدّى."),
    ("حالات بها ملاحظات", "عدد الحالات المختلفة اللي فيها إهمال أو خطأ أو وعد مكسور (الحالة اللي فيها أكتر من مشكلة بتتعد مرة واحدة)."),
    ("نسبة الملاحظات %", "حالات بها ملاحظات ÷ إجمالي حالات المحصل. 🔴 50% فأكتر • 🟠 من 25% لـ 50% • 🟢 أقل من 25%."),
    ("صحة المحفظة", "نسبة الحالات اللي مفيهاش إهمال ولا خطأ ولا وعد مكسور."),
]


def portfolio_summary(ctx, res, summ, n_problem):
    c, df = ctx["cols"], ctx["df"]
    n = len(df)
    cnt = lambda d: 0 if d is None else len(d)
    neg, err, std, brk = (res.get(k) for k in ("neg", "err", "std", "brk"))
    net = to_num(df[c["net"]]).fillna(0).sum() if c["net"] else 0
    n_coll = df[c["sales"]].nunique() if c["sales"] else 0
    lines = [f"المحفظة فيها <b>{n:,}</b> حالة (بعد استبعاد {ctx['n_raw'] - n:,} صف) على <b>{n_coll}</b> محصل، إجمالي المديونية <b>{fmt_money(net)}</b>."]
    lines.append(f"اللي محتاج تدخل فيه: <b>{n_problem:,}</b> حالة (<b>{rpct(n_problem, n)}%</b>) — إهمال <b>{cnt(neg):,}</b> • أخطاء حالات <b>{cnt(err):,}</b> • وعود مكسورة <b>{cnt(brk):,}</b>.")
    if cnt(std):
        lines.append(f"فيه <b>{cnt(std):,}</b> وعد قائم النهارده محتاج متابعة.")
    if len(summ) >= 2:
        hi, lo = summ.iloc[0], summ.iloc[-1]
        lines.append(f"أكتر محصل عليه ملاحظات: <b>{hi['المحصل']}</b> ({int(hi['حالات بها ملاحظات'])} حالة = {hi['نسبة الملاحظات %']}%) — وأقلهم: <b>{lo['المحصل']}</b> ({lo['نسبة الملاحظات %']}%).")
    if neg is not None and len(neg) and "فرق_الأيام" in neg.columns and neg["فرق_الأيام"].notna().any():
        lines.append(f"أطول حالة إهمال بقالها <b>{int(neg['فرق_الأيام'].max())}</b> يوم من غير متابعة.")
    return lines


def ptab_overview(ctx, res, today):
    c, df = ctx["cols"], ctx["df"]
    n = len(df)
    sc = c["sales"]
    neg, err, std, brk = (res.get(k) for k in ("neg", "err", "std", "brk"))
    cnt = lambda d: 0 if d is None else len(d)
    net_total = to_num(df[c["net"]]).fillna(0).sum() if c["net"] else 0
    n_prom = cnt(std) + cnt(brk)
    idx = [res[k].index.values for k in ("neg", "err", "brk") if res.get(k) is not None and len(res[k])]
    n_problem = len(np.unique(np.concatenate(idx))) if idx else 0
    health = 100 - rpct(n_problem, n)
    summ = collector_summary(ctx, res)

    summary_box("الخلاصة", portfolio_summary(ctx, res, summ, n_problem),
                _ring(health, GOOD if health >= 75 else (WARN if health >= 50 else BAD), "صحة المحفظة"))

    grp("حجم المحفظة")
    kpi_row([
        dict(label="إجمالي الحالات", value=fmt_int(n), sub=f"بعد استبعاد <b>{ctx['n_raw'] - n:,}</b> صف", color=PRIMARY),
        dict(label="عدد المحصلين", value=str(df[sc].nunique()) if sc else "—", sub="أسماء محصلين صالحة فقط", color=ACCENT),
        dict(label="إجمالي المديونية", value=fmt_money(net_total), sub=f"{net_total:,.0f}", color=SECONDARY),
        dict(label="حالات من غير ملاحظات", value=fmt_int(n - n_problem), sub=f"<b>{health:.1f}%</b> من المحفظة"),
    ])
    grp("اللي محتاج تدخل فيه")
    kpi_row([
        dict(label="حالات الإهمال", value=fmt_int(cnt(neg)), sub=f"<b>{rpct(cnt(neg), n)}%</b> من المحفظة", bar=rpct(cnt(neg), n), color=C_NEG),
        dict(label="أخطاء الحالات", value=fmt_int(cnt(err)), sub=f"<b>{rpct(cnt(err), n)}%</b> من المحفظة", bar=rpct(cnt(err), n), color=C_ERR),
        dict(label="وعود مكسورة", value=fmt_int(cnt(brk)), sub=f"<b>{rpct(cnt(brk), n_prom)}%</b> من إجمالي الوعود" if n_prom else "", bar=rpct(cnt(brk), n_prom), color=C_BRK),
        dict(label="وعود قائمة (النهارده)", value=fmt_int(cnt(std)), sub="محتاجة متابعة النهارده", bar=rpct(cnt(std), n_prom), color=C_STD),
    ])

    if len(summ):
        sec("المحصلين: مين محتاج متابعة؟", "مرتبين من الأعلى ملاحظات للأقل")
        explain("المستوى: 🔴 50% فأكتر من حالات المحصل فيها ملاحظة • 🟠 من 25% لـ 50% • 🟢 أقل من 25%.")
        tbl = summ.copy()
        tbl.insert(1, "المستوى", tbl["نسبة الملاحظات %"].map(_level))
        order = ["المحصل", "المستوى", "إجمالي الحالات", "الإهمال", "أخطاء الحالات", "وعود مكسورة", "وعود قائمة",
                 "حالات بها ملاحظات", "نسبة الملاحظات %", "إجمالي المديونية"]
        tbl = tbl[[x for x in order if x in tbl.columns]]
        df_view(tbl, height=min(520, 60 + 36 * len(tbl)), progress_cols={"نسبة الملاحظات %": 100})

        sec("توزيع الملاحظات")
        a, b = st.columns([1.5, 1])
        with a, card("لكل محصل"):
            show(stacked_hbar(summ, "المحصل", [("الإهمال", "الإهمال", C_NEG), ("أخطاء الحالات", "أخطاء الحالات", C_ERR),
                                               ("وعود مكسورة", "وعود مكسورة", C_BRK), ("وعود قائمة", "وعود قائمة", C_STD)]))
        with b, card("حسب النوع"):
            parts = [("الإهمال", cnt(neg), C_NEG), ("أخطاء الحالات", cnt(err), C_ERR), ("وعود مكسورة", cnt(brk), C_BRK), ("وعود قائمة", cnt(std), C_STD)]
            parts = [p for p in parts if p[1] > 0]
            if parts:
                show(donut([p[0] for p in parts], [p[1] for p in parts], [p[2] for p in parts], center=f"{sum(p[1] for p in parts):,}", h=_row_h(min(15, len(summ))) + 40))
            else:
                st.caption("لا توجد ملاحظات")
    glossary(PORT_GLOSSARY)
    return summ


# الأغمق = إهمال أطول
_BUCKET_COLORS = {0: "#D9A441", 1: WARN, 2: "#C8553D", 3: BAD, 4: "#7A1F3D", 5: GRAY}


def _bucket_key(label):
    m = re.search(r"\d+", str(label))
    if not m:
        return 5
    return sum(int(m.group()) > e for e in (14, 30, 60)) + (1 if str(label).startswith("أكتر") else 0)


def ptab_neglect(ctx0, today, names_sel, extra, req):
    ctx = _tab_source("neg", ctx0, names_sel, extra, req)
    c, df = ctx["cols"], ctx["df"]
    if not c["sub"]:
        _show_missing(["Sub State"], ctx)
        return None
    file_states = sorted({str(x).strip() for x in ctx["df_all"][c["sub"]].dropna() if norm_ar(x) not in _BLANK_KEYS})
    dkeys = {state_key(s) for s in NEGLECT_DEFAULT_STATES}
    default = [s for s in file_states if state_key(s) in dkeys] or file_states[:9]
    o1, o2, o3 = st.columns([3, 1, 1])
    sel = o1.multiselect("حالات Sub State المستهدفة", [BLANK_LABEL] + file_states,
                         default=[BLANK_LABEL] + default, key="pf_neg_states")
    inc_blank = BLANK_LABEL in sel
    sel_real = [x for x in sel if x != BLANK_LABEL]
    thr = o2.number_input("أيام الإهمال أكبر من", min_value=1, max_value=60, value=7, key="pf_neg_days")
    inc = o3.checkbox("اعتبر (بدون تاريخ متابعة) مهمل", value=False, key="pf_neg_missing")
    explain(f"الإهمال = حالة من الحالات المختارة + تاريخ المتابعة مش النهارده ({today}) + آخر متابعة من أكتر من {int(thr)} يوم. "
            "(فاضي) معناها Sub State مفيهوش قيمة.")
    w, miss = calc_neglect(ctx, today, {state_key(s) for s in sel_real}, int(thr), inc, inc_blank)
    if miss:
        _show_missing(miss, ctx)
        return None
    sc = c["sales"]
    n_t = int(neglect_state_mask(df, c["sub"], {state_key(s) for s in sel_real}, inc_blank).sum())
    amt = to_num(w[c["net"]]).fillna(0).sum() if c["net"] and len(w) else 0
    kpi_row([
        dict(label="حالات الإهمال", value=fmt_int(len(w)), sub=f"<b>{rpct(len(w), n_t)}%</b> من الحالات المستهدفة ({n_t:,})", color=C_NEG),
        dict(label="عدد المحصلين", value=str(w[sc].nunique()) if len(w) else "0", color=ACCENT),
        dict(label="متوسط أيام الإهمال", value=f"{w['فرق_الأيام'].mean():.1f}" if len(w) and w['فرق_الأيام'].notna().any() else "—",
             sub=f"أقصى <b>{int(w['فرق_الأيام'].max())}</b> يوم" if len(w) and w['فرق_الأيام'].notna().any() else "", color=C_NEG),
        dict(label="مديونية الحالات المهملة", value=fmt_money(amt), sub=f"{amt:,.0f}", color=SECONDARY),
    ])
    if not len(w):
        st.success("مفيش حالات إهمال بالشروط دي")
        return None
    a, b = st.columns(2)
    with a:
        _by_collector_bar(w, sc, C_NEG, "حالات الإهمال لكل محصل")
    with b, card("شرائح الإهمال"):
        v = w["شريحة_الإهمال"].value_counts()
        v = v.reindex(sorted(v.index, key=_bucket_key))
        show(donut(list(v.index), list(v.values), [_BUCKET_COLORS[_bucket_key(x)] for x in v.index], center=f"{len(w):,}", h=_row_h(min(15, w[sc].nunique()))))
    a, b = st.columns(2)
    with a, card("حسب Sub State"):
        v = sub_clean(w[c["sub"]]).value_counts().rename_axis("s").reset_index(name="n")
        show(hbar(v, "s", "n", SECONDARY, max_rows=10))
    with b, card("متوسط أيام الإهمال لكل محصل"):
        g = w.groupby(sc)["فرق_الأيام"].mean().round(1).rename("avg").reset_index().rename(columns={sc: "المحصل"})
        show(hbar(g, "المحصل", "avg", C_NEG, text_fmt="{:.1f}"))
    summ = w.groupby(sc).agg(**{"عدد حالات الإهمال": (sc, "size"), "متوسط الأيام": ("فرق_الأيام", "mean")}).round(1).reset_index().sort_values("عدد حالات الإهمال", ascending=False)
    sec("تفاصيل الحالات")
    w_view = _detail_view(w, sc, extra_filter_key="pf_neg_filter")
    download_btn("تحميل تقرير الإهمال Excel", {"تقرير الإهمال": w, "تجميع المحصلين": summ}, f"EJADA_neglect_{today}.xlsx", "pf_neg_dl")
    return w


def ptab_errors(ctx0, today, names_sel, extra, req):
    ctx = _tab_source("err", ctx0, names_sel, extra, req)
    c = ctx["cols"]
    explain("بنقارن Sub State بـ Payment وNet Amount. مثلًا (سدد كامل المديونية) لازم يكون فيه Payment ومتبقي أقل من 50، "
            "وأي Payment من غير حالة سداد بيتعد خطأ. وحالة (مسدد مسبقًا) لازم يكون فيها Payment أكبر من صفر.")
    w, miss = calc_errors(ctx)
    if miss:
        _show_missing(miss, ctx)
        return None
    n = len(ctx["df"])
    kpi_row([
        dict(label="أخطاء الحالات", value=fmt_int(len(w)), sub=f"<b>{rpct(len(w), n)}%</b> من المحفظة", color=C_ERR),
        dict(label="عدد المحصلين", value=str(w[c["sales"]].nunique()) if len(w) and c["sales"] else "0", color=ACCENT),
        dict(label="مديونية الحالات", value=fmt_money(to_num(w[c["net"]]).fillna(0).sum()) if len(w) else "0", color=SECONDARY),
    ])
    if not len(w):
        st.success("مفيش أخطاء حالات بالقواعد الحالية")
        return None
    a, b = st.columns(2)
    with a, card("أسباب الأخطاء"):
        parts = w["سبب_الخطأ"].str.split(" | ", regex=False).explode().value_counts()
        show(hbar(parts.rename_axis("s").reset_index(name="n"), "s", "n", SECONDARY))
    with b:
        if c["sales"]:
            _by_collector_bar(w, c["sales"], C_ERR, "الأخطاء لكل محصل")
    sec("تفاصيل الأخطاء")
    _detail_view(w, c["sales"], extra_filter_key="pf_err_filter") if c["sales"] else df_view(w)
    download_btn("تحميل أخطاء الحالات Excel", {"أخطاء الحالات": w}, f"EJADA_case_errors_{today}.xlsx", "pf_err_dl")
    return w


def ptab_promises(ctx0, today, names_sel, extra, req, kind):
    key = "std" if kind == "standing" else "brk"
    ctx = _tab_source(key, ctx0, names_sel, extra, req)
    c = ctx["cols"]
    mode = "today"
    if kind == "standing":
        mode = "from_today" if st.checkbox("اعتبر الوعد قائم لو تاريخه (اليوم أو بعده)", value=False, key="pf_std_mode") else "today"
    explain("الوعد القائم = (واعد بالسداد) وتاريخ المتابعة النهارده." if kind == "standing"
            else "الوعد المكسور = (واعد بالسداد) وتاريخ المتابعة عدّى من غير ما الحالة تتحدث.")
    w, miss = calc_promises(ctx, today, kind, mode)
    if miss:
        _show_missing(miss, ctx)
        return None
    sc = c["sales"]
    amt = to_num(w[c["net"]]).fillna(0).sum() if c["net"] and len(w) else 0
    color = C_STD if kind == "standing" else C_BRK
    label = "الوعود القائمة" if kind == "standing" else "الوعود المكسورة"
    k = [dict(label=label, value=fmt_int(len(w)), color=color),
         dict(label="عدد المحصلين", value=str(w[sc].nunique()) if len(w) else "0", color=ACCENT),
         dict(label="مديونية الوعود", value=fmt_money(amt), sub=f"{amt:,.0f}", color=SECONDARY)]
    if kind == "broken" and len(w):
        k.append(dict(label="متوسط التأخر", value=f"{w['أيام_التأخر'].mean():.1f} يوم", sub=f"أقصى <b>{int(w['أيام_التأخر'].max())}</b> يوم", color=BAD))
    kpi_row(k)
    if not len(w):
        st.info("لا توجد وعود بهذا الشرط")
        return None
    a, b = st.columns(2)
    with a:
        _by_collector_bar(w, sc, color, f"{label} لكل محصل")
    with b:
        if kind == "broken":
            with card("شرائح التأخر"):
                v = w["شريحة_التأخر"].value_counts().reindex(["1–3 أيام", "4–7 أيام", "8–14 يوم", "أكتر من 14 يوم"]).dropna()
                show(donut(list(v.index), list(v.values), [{"1–3 أيام": WARN, "4–7 أيام": "#C8553D", "8–14 يوم": BAD}.get(x, "#7A1F3D") for x in v.index], center=f"{len(w):,}", h=_row_h(min(15, w[sc].nunique()))))
        else:
            with card("موعد الاستحقاق"):
                v = w["أيام_للاستحقاق"].value_counts().sort_index()
                fig = go.Figure(go.Bar(x=[("اليوم" if i == 0 else f"بعد {i} يوم") for i in v.index], y=v.values,
                                       text=v.values, textposition="outside", cliponaxis=False, width=0.4 if len(v) < 3 else None,
                                       marker=dict(color=GOOD)))
                show(vbar_clean(fig, v.max(), 300))
    summ = w.groupby(sc).size().rename("العدد").reset_index().sort_values("العدد", ascending=False)
    if c["net"]:
        summ = summ.merge(w.assign(_a=to_num(w[c["net"]]).fillna(0)).groupby(sc)["_a"].sum().rename("المديونية").reset_index(), on=sc, how="left")
    sec("تفاصيل الوعود")
    _detail_view(w, sc, extra_filter_key=f"pf_{key}_filter")
    download_btn(f"تحميل {label} Excel", {label: w, "تجميع المحصلين": summ}, f"EJADA_{key}_promises_{today}.xlsx", f"pf_{key}_dl")
    return w


def portfolio_page():
    inject_css()
    with _ctrl_box():
        top2, top3, c_set, c_exc = _cols([2.6, 1.1, 1.1, 1.1])
        up = top2.file_uploader("ملف المحفظة (Excel / CSV)", type=["xlsx", "xls", "csv"], key="pf_main")
        today = top3.date_input("تاريخ التحليل", value=datetime.today().date(), key="pf_today", label_visibility="collapsed")

        if up is None:
            empty_state("ارفع ملف المحفظة",
                        "هيتولّد تلقائيًا: الإهمال • أخطاء الحالات • الوعود القائمة • الوعود المكسورة — "
                        "وتقدر تستخدم أي تبة لوحدها بملف مستقل. المحافظ (Archive / PIM / Missing Documents / Hold) بتتستبعد تلقائيًا.")
            return
        try:
            raw, sheet = load_table(up.getvalue(), up.name, PORT_KW)
        except Exception as e:
            st.error(f"تعذر قراءة الملف: {e}")
            return

        pcols = portfolio_columns(raw)
        c0 = detect_pcols(raw)
        names_sel, extra, req = exclusion_ui(raw, pcols, c0["sales"], "pf", boxed=c_set)
        ctx = make_ctx(raw, names_sel, extra, req)
        exclusion_summary(len(raw), len(ctx["df"]), ctx["rep"], c_exc, [(f"الشيت: {sheet}", ""), (f"تاريخ التحليل: {today}", "")])
        if ctx["df"].empty:
            st.warning("مفيش صفوف بعد الاستبعاد.")
            return
        ctx = portfolio_filters(ctx)
        if ctx["df"].empty:
            st.warning("مفيش حالات بالفلاتر دي. شيل فلتر منهم.")
            return

    # نتائج الملف الرئيسي (للنظرة العامة والشيت الكامل)
    states_default = {state_key(s) for s in NEGLECT_DEFAULT_STATES}
    res = {}
    res["neg"], _ = calc_neglect(ctx, today, states_default, 7, False, True)
    res["err"], _ = calc_errors(ctx)
    res["std"], _ = calc_promises(ctx, today, "standing", "today")
    res["brk"], _ = calc_promises(ctx, today, "broken", "today")

    tabs = st.tabs(["الملخص", "الإهمال", "أخطاء الحالات", "الوعود القائمة", "الوعود المكسورة", "تحميل الشيت الكامل"])
    with tabs[0]:
        summ = ptab_overview(ctx, res, today)
    with tabs[1]:
        ptab_neglect(ctx, today, names_sel, extra, req)
    with tabs[2]:
        ptab_errors(ctx, today, names_sel, extra, req)
    with tabs[3]:
        ptab_promises(ctx, today, names_sel, extra, req, "standing")
    with tabs[4]:
        ptab_promises(ctx, today, names_sel, extra, req, "broken")
    with tabs[5]:
        sec("الشيت الكامل", "كل التبات في ملف Excel واحد، حسب الفلاتر المختارة فوق (الإهمال: أكتر من 7 أيام)")
        sheets = {
            "ملخص المحصلين": summ,
            "الإهمال": res["neg"], "أخطاء الحالات": res["err"],
            "الوعود القائمة": res["std"], "الوعود المكسورة": res["brk"],
            "المستبعد": ctx["excluded"],
        }
        desc = {
            "ملخص المحصلين": "كل محصل: حالاته، الإهمال، الأخطاء، الوعود، ونسبة الملاحظات",
            "الإهمال": "الحالات المهملة بالتفصيل + عدد أيام الإهمال",
            "أخطاء الحالات": "الحالات اللي Sub State فيها بيتعارض مع Payment/Net + سبب الخطأ",
            "الوعود القائمة": "وعود السداد اللي موعدها النهارده",
            "الوعود المكسورة": "وعود السداد اللي موعدها عدّى + أيام التأخر",
            "المستبعد": "الصفوف اللي اتشالت (محافظ مستبعدة / بدون محصل) — للمراجعة",
        }
        rows = [{"الشيت": k, "فيه إيه": desc.get(k, ""), "عدد الصفوف": 0 if v is None else len(v)} for k, v in sheets.items()]
        df_view(pd.DataFrame(rows), height=260)
        download_btn("تحميل الشيت الكامل (كل التبات)", sheets, f"EJADA_portfolio_full_{today}.xlsx", "pf_full_dl")
        st.caption("لتغيير حالات الإهمال أو عدد الأيام: عدّلهم من تبة الإهمال وحمّل منها.")


# ============================================================================
#                         ⑪  داشبورد السدادات
# ============================================================================
PAY_KW = ("amount", "مبلغ", "payment", "date", "تاريخ", "debitor", "debtor", "collector", "سداد")
PAY_FIELDS = [
    ("portfolio", "المحفظة", ["Portfolio Name", "Portfolio", "اسم المحفظة"], ["portfolio", "محفظ"], None),
    ("collector", "المحصل", ["Collector", "Sales Person", "Created By", "Create By", "Agent", "اسم المحصل", "المحصل"],
     ["collector", "sales person", "محصل", "created by"], None),
    ("debtor", "المدين / رقم الحساب", ["Debitor", "Debtor", "Customer Account Number", "Account Number", "رقم المدين", "المدين", "رقم الحساب"],
     ["debitor", "debtor", "account", "مدين"], None),
    ("date", "تاريخ السداد", ["Date of Creation", "Payment Date", "Creation Date", "Posting Date", "تاريخ السداد", "تاريخ الإنشاء"],
     ["payment date", "date of creation", "تاريخ السداد", "تاريخ الانشاء"], None),
    ("amount", "مبلغ السداد", ["Amount", "Payment Amount", "Paid Amount", "Payment", "Total Amount", "المبلغ", "مبلغ السداد", "المبلغ المدفوع"],
     ["amount", "مبلغ", "payment"], ["date", "تاريخ", "type", "method", "نوع", "طريقه"]),
    ("type", "نوع / طريقة السداد", ["Payment Type", "Payment Method", "Type", "نوع السداد", "طريقة السداد"],
     ["payment type", "method", "نوع السداد", "طريقه"], None),
]
_AMT_EDGES = [0, 500, 1000, 5000, 10000, 50000, float("inf")]
_AMT_LABELS = ["أقل من 500", "500 – 1,000", "1,000 – 5,000", "5,000 – 10,000", "10,000 – 50,000", "50,000 فأكتر"]


def prepare_payments(df, m, drop_nonpositive=True):
    w = df.copy()
    w["_amt"] = to_num(w[m["amount"]]).astype(float)
    w["_coll"] = w[m["collector"]].astype(str).str.strip().map(short_name)
    w["_debtor"] = w[m["debtor"]].map(norm_id) if m.get("debtor") else ""
    w["_dt"] = to_dt(w[m["date"]])
    w["_date"] = w["_dt"].dt.normalize()
    w["_port"] = w[m["portfolio"]].astype(str).str.strip() if m.get("portfolio") else "—"
    w["_type"] = w[m["type"]].astype(str).str.strip() if m.get("type") else "—"
    n_bad = int((w["_amt"].isna() | (w["_amt"] <= 0)).sum())
    if drop_nonpositive:
        w = w[w["_amt"] > 0]
    return w, n_bad


def payments_notes(w, ct):
    import html as _h
    esc = lambda x: _h.escape(str(x))
    n, tot = len(w), w["_amt"].sum()
    d = w.loc[w["_debtor"] != "", "_debtor"].nunique()
    notes = [f"إجمالي <b>{n:,}</b> سداد بمبلغ <b>{tot:,.0f}</b> من <b>{d:,}</b> مدين، بمتوسط <b>{tot / n:,.0f}</b> للسداد (الوسيط <b>{w['_amt'].median():,.0f}</b>)."]
    if len(ct) >= 1:
        top = ct.iloc[0]
        notes.append(f"أعلى محصل تحصيلًا: <b>{esc(top['المحصل'])}</b> ({top['إجمالي المبلغ']:,.0f} = <b>{top['نسبة من الإجمالي %']:.1f}%</b> من الإجمالي، {int(top['عدد السدادات']):,} سداد).")
    if len(ct) >= 3:
        notes.append(f"أكبر 3 محصلين بيمثلوا <b>{ct.head(3)['نسبة من الإجمالي %'].sum():.1f}%</b> من إجمالي السدادات.")
    if len(ct) >= 2:
        best = ct.sort_values("متوسط السداد", ascending=False).iloc[0]
        notes.append(f"أعلى متوسط قيمة سداد: <b>{esc(best['المحصل'])}</b> ({best['متوسط السداد']:,.0f}).")
    srt = w["_amt"].sort_values(ascending=False)
    top10 = srt.head(max(1, int(len(srt) * 0.1))).sum()
    notes.append(f"أكبر 10% من السدادات (<b>{max(1, int(len(srt) * 0.1)):,}</b> سداد) بتمثل <b>{rpct(top10, tot)}%</b> من إجمالي المبلغ.")
    big = w.loc[w["_amt"].idxmax()]
    notes.append(f"أكبر سداد: <b>{big['_amt']:,.0f}</b> — المحصل <b>{esc(big['_coll'])}</b>" + (f" بتاريخ <b>{big['_date']:%Y-%m-%d}</b>." if pd.notna(big["_date"]) else "."))
    if w["_date"].notna().any() and w["_date"].nunique() > 1:
        dd = w.groupby("_date")["_amt"].sum()
        notes.append(f"أعلى يوم تحصيل: <b>{dd.idxmax():%Y-%m-%d}</b> ({dd.max():,.0f})، وأقله <b>{dd.idxmin():%Y-%m-%d}</b> ({dd.min():,.0f}).")
    rep_n = int((w[w["_debtor"] != ""].groupby("_debtor").size() > 1).sum())
    if rep_n:
        notes.append(f"<b>{rep_n:,}</b> مدين سدّدوا أكتر من مرة (تفاصيلهم في تبة التفاصيل).")
    return notes


def pay_collector_table(w):
    g = w.groupby("_coll")
    ct = pd.DataFrame({
        "عدد السدادات": g.size(),
        "إجمالي المبلغ": g["_amt"].sum(),
        "متوسط السداد": g["_amt"].mean(),
        "عدد المدينين": g["_debtor"].apply(lambda x: x[x != ""].nunique()),
    }).reset_index().rename(columns={"_coll": "المحصل"})
    ct["نسبة من الإجمالي %"] = ct["إجمالي المبلغ"] / ct["إجمالي المبلغ"].sum() * 100
    return ct.sort_values("إجمالي المبلغ", ascending=False).reset_index(drop=True).round(2)


def pay_tab_report(w, ct, extra=None):
    explain("صفحة واحدة مجمّعة للسدادات: مؤشرات ورسومات وملاحظات، ومعاها النمو والتارجت لو متاحين. صوّرها أو حمّلها كملف HTML واحد وابعته. الفترة بتتحدد من الفلاتر فوق.")
    d0, d1 = w["_date"].min(), w["_date"].max()
    period = f"من {_ltr(f'{d0:%Y-%m-%d}')} إلى {_ltr(f'{d1:%Y-%m-%d}')}" if pd.notna(d0) and pd.notna(d1) else ""
    with st.expander("إعدادات التقرير", expanded=False):
        c1, c2, c3 = st.columns([2.4, 1.6, 1.2])
        title = c1.text_input("عنوان التقرير", value="تقرير السدادات", key="pay_title")
        company = c2.text_input("اسم الشركة (اختياري)", value="", key="pay_company")
        show_notes = c3.checkbox("إظهار الملاحظات", value=True, key="pay_notes")
        x_g = c1.checkbox("إظهار النمو", value=True, key="pay_rep_g")
        x_t = c2.checkbox("إظهار التارجت", value=True, key="pay_rep_t")
    G = (extra or {}).get("g") if x_g else None
    TR = (extra or {}).get("r") if x_t else None
    P = REPORT_PAL["أزرق"]
    n, tot = len(w), w["_amt"].sum()
    _dd = w.dropna(subset=["_date"]).groupby("_date")["_amt"].agg(["size", "sum"])   # خط الاتجاه اليومي
    kpis = [
        dict(label="إجمالي المبلغ", value=f"{tot:,.0f}", spark=_spark_vals(_dd["sum"]), color=P["mid"]),
        dict(label="عدد السدادات", value=f"{n:,}", spark=_spark_vals(_dd["size"]), color=P["mid"]),
        dict(label="متوسط السداد", value=f"{tot / n:,.0f}", color=P["dark"]),
        dict(label="عدد المدينين", value=f"{w.loc[w['_debtor'] != '', '_debtor'].nunique():,}", color=P["mid"]),
        dict(label="عدد المحصلين", value=str(len(ct)), color=P["dark"]),
    ]
    if G or TR:   # 3 كروت في الصف بدل كارت وحيد في سطر تاني
        kpis.pop()
    if G:
        kpis.insert(1, dict(label=f"نمو المبلغ في {_AR_MONTHS[G['month'].month - 1]}", value=_g_txt(G["g"]), color=P["mid"] if G["g"] >= 0 else BAD, sub="عن الشهر اللي قبله" + (" لنفس عدد الأيام" if G["part"] else "")))
    if TR:
        kpis.insert(1, dict(label=f"تحقيق تارجت {_AR_MONTHS[TR['month'].month - 1]}", value=f"{TR['pct']:,.1f}%", color=P["mid"], bar=TR["pct"], sub=f"<b>{TR['got']:,.0f}</b> من <b>{TR['target']:,.0f}</b>"))
    # 1) إجمالي لكل محصل
    d = ct.sort_values("إجمالي المبلغ", ascending=True).tail(15)
    f1 = go.Figure(go.Bar(
        x=d["إجمالي المبلغ"], y=d["المحصل"], orientation="h", marker=dict(color=P["dark"]),
        text=[f"{a:,.0f}  ({b:.1f}%)" for a, b in zip(d["إجمالي المبلغ"], d["نسبة من الإجمالي %"])],
        textposition="outside", cliponaxis=False, hovertemplate="%{y}<br>%{x:,.0f}<extra></extra>"))
    _h = max(340, _row_h(len(d)))
    f1 = rtl_bars(style(f1, _h, legend=False), d["إجمالي المبلغ"].max(), 2.5 if _is_phone() else 1.95)
    # 2) عبر الوقت: التجميع بيتحدد من طول الفترة
    t2, f2 = pay_period_fig(w, with_amount=not G, h=_h)
    # 3) توزيع أحجام السدادات
    bk = pd.cut(w["_amt"], _AMT_EDGES, labels=_AMT_LABELS, right=False).value_counts().reindex(_AMT_LABELS).fillna(0)
    f3 = go.Figure(go.Bar(x=[_range_lab(x).replace(" – ", " –<br>") for x in bk.index], y=[int(v) for v in bk.values], marker=dict(color=P["mid"]),
                          text=[f"{int(v):,} ({rpct(v, n)}%)" for v in bk.values], textposition="outside", cliponaxis=False))
    f3 = vbar_clean(f3, bk.max(), 340)
    if _is_phone():   # بالعرض عشان الكلام ما يميلش
        q3 = bk.iloc[::-1]
        f3 = go.Figure(go.Bar(x=[int(v) for v in q3.values], y=[_range_lab(x) for x in q3.index], orientation="h", marker=dict(color=P["mid"]),
                              text=[f"{int(v):,} ({rpct(v, n)}%)" for v in q3.values], textposition="outside", cliponaxis=False))
        f3 = rtl_bars(style(f3, 280, legend=False), bk.max(), 1.9)
    # 4) محفظة / نوع / متوسط لكل محصل
    if w["_port"].nunique() > 1:
        t4, g4 = "إجمالي السدادات حسب المحفظة", w.groupby("_port")["_amt"].sum().sort_values()
    elif w["_type"].nunique() > 1:
        t4, g4 = "إجمالي السدادات حسب النوع", w.groupby("_type")["_amt"].sum().sort_values()
    else:
        t4, g4 = "متوسط قيمة السداد لكل محصل", ct.set_index("المحصل")["متوسط السداد"].sort_values()
    g4 = g4.tail(12)
    f4 = go.Figure(go.Bar(x=g4.values, y=list(g4.index), orientation="h", marker=dict(color=P["mid"]),
                          text=[f"{v:,.0f}" for v in g4.values], textposition="outside", cliponaxis=False))
    f4 = rtl_bars(style(f4, 340 if len(g4) <= 8 else _row_h(len(g4)), legend=False), g4.max(), 2.1 if _is_phone() else 1.5)
    if len(g4) <= 4:
        f4.update_layout(bargap=0.6)

    charts = [("إجمالي السدادات لكل محصل", f1), (t2, f2), ("عدد السدادات حسب حجم المبلغ", f3), (t4, f4)]
    more = []
    if TR:
        more.append((f"نسبة تحقيق التارجت، {_p_name(TR['month'], False)}", target_fig(TR)))
    if G:
        more.append(("التحصيل ومعدل النمو لكل شهر", growth_fig(G["tr"], False, G["part"])))
    # رسمتين جنب بعض لو الشهور قليلة، غير كده كل واحدة بعرض الصفحة عشان الأرقام تبان
    wide = {} if len(more) == 2 and len(G["tr"]) <= 6 else {t_: "w gs" if G and t_ == more[-1][0] else "w" for t_, _f in more}
    charts = more + charts
    notes = payments_notes(w, ct) if show_notes else None
    if notes is not None:
        add = target_notes(TR) if TR else []
        if G:
            add.append(f"تحصيل {_p_name(G['month'], False)} {'زاد' if G['g'] >= 0 else 'قلّ'} بنسبة <b>{abs(G['g']):,.1f}%</b> عن {_p_name(G['pa'], False)}"
                       + (f" (مقارنة أول <b>{(G['pb'] - G['pa']).days + 1}</b> يوم من كل شهر)." if G["part"] else "."))
        notes = notes[:1] + add + notes[1:]
    canvas = _box("report_canvas")
    with canvas:
        sub = "، ".join(x for x in (company.strip(), who_txt(st.session_state.get("dash_pay_colls")), period) if x)
        _logo_banner(title, sub, f"{tot:,.0f}", P["grad"])
        kpi_row(kpis)
        half = [c_ for c_ in charts if c_[0] not in wide]
        for grp_ in [[c_] for c_ in charts if c_[0] in wide] + [half[i:i + 2] for i in range(0, len(half), 2)]:
            for box, (tt, fg) in zip(st.columns(2) if len(grp_) == 2 else [st.container()], grp_):
                with box, card(tt):
                    show(fg, f"pay_rep_{tt}")
        if notes:
            with card("ملاحظات"):
                notes_list(notes)
    html_doc = build_report_html(title, sub, kpis, charts, P, notes, wide)
    st.download_button("تحميل التقرير كصفحة HTML (للإرسال)", data=export_html(html_doc).encode("utf-8"),
                       file_name=f"EJADA_payments_report_{datetime.today():%Y-%m-%d}.html", mime="text/html",
                       key="pay_html", type="primary", **_DL, **_W)


def pay_tab_collectors(ct):
    explain("كل محصل: عدد السدادات وإجمالي المبلغ ومتوسط السداد وعدد المدينين ونسبته من الإجمالي. مرتب بالأعلى تحصيلًا.")
    df_view(ct, height=min(560, 60 + 36 * len(ct)), progress_cols={"نسبة من الإجمالي %": 100})
    download_btn("تحميل أداء المحصلين Excel", {"أداء المحصلين": ct}, f"EJADA_payments_collectors_{datetime.today():%Y-%m-%d}.xlsx", "pay_coll_dl", primary=False)


def pay_tab_details(w):
    explain("أكبر 20 سداد، والمدينين اللي سدّدوا أكتر من مرة.")
    cols = ["_date", "_coll", "_debtor", "_amt"] + (["_port"] if w["_port"].nunique() > 1 else []) + (["_type"] if w["_type"].nunique() > 1 else [])
    names = {"_date": "التاريخ", "_coll": "المحصل", "_debtor": "المدين", "_amt": "المبلغ", "_port": "المحفظة", "_type": "النوع"}
    top = w.sort_values("_amt", ascending=False).head(20)[cols].rename(columns=names).reset_index(drop=True)
    sec("أكبر 20 سداد")
    df_view(top, height=420)
    wd = w[w["_debtor"] != ""]
    gr = wd.groupby("_debtor").agg(**{"عدد السدادات": ("_amt", "size"), "إجمالي المبلغ": ("_amt", "sum"),
                                     "آخر سداد": ("_date", "max"), "المحصل": ("_coll", "last")}).reset_index().rename(columns={"_debtor": "المدين"})
    rp = gr[gr["عدد السدادات"] > 1].sort_values("عدد السدادات", ascending=False).reset_index(drop=True)
    sec("مدينين سدّدوا أكتر من مرة", f"{len(rp):,} مدين")
    if len(rp):
        df_view(rp, height=380)
    else:
        st.info("مفيش مدين سدّد أكتر من مرة.")
    download_btn("تحميل التفاصيل Excel", {"أكبر السدادات": top, "سداد متكرر": rp}, f"EJADA_payments_details_{datetime.today():%Y-%m-%d}.xlsx", "pay_det_dl", primary=False)


_AR_MONTHS = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def growth_pct(cur, prev):
    """معدل النمو = (الحالي - السابق) ÷ السابق × 100. لو السابق صفر مفيش نسبة"""
    return (cur - prev) / prev * 100 if prev else None


def _g_txt(p, none="—"):
    if p is None or pd.isna(p):
        return none
    return "0.0%" if abs(p) < 0.05 else f"{p:+,.1f}%"


def _g_html(p):
    return f'<bdi dir="ltr">{_g_txt(p)}</bdi>'


def _p_start(dates, weekly):
    """بداية الفترة لكل تاريخ: أول الشهر، أو يوم الأحد في الأسبوعي"""
    if weekly:
        return dates - pd.to_timedelta((dates.dt.dayofweek + 1) % 7, unit="D")
    return dates.dt.to_period("M").dt.start_time


def _p_shift(s, k, weekly):
    return s + (pd.Timedelta(days=7 * k) if weekly else pd.DateOffset(months=k))


def _p_end(s, weekly):
    return _p_shift(s, 1, weekly) - pd.Timedelta(days=1)


def _p_name(s, weekly):
    return f"أسبوع {s:%Y-%m-%d}" if weekly else f"{_AR_MONTHS[s.month - 1]} {s.year}"


def growth_windows(cur, dmax, weekly, fair):
    """بيرجع (بداية ونهاية الفترة الحالية، بداية ونهاية السابقة). fair = نفس عدد الأيام لو الحالية لسه ما خلصتش"""
    c1, p0 = _p_end(cur, weekly), _p_shift(cur, -1, weekly)
    p1 = _p_end(p0, weekly)
    if fair and dmax < c1:
        c1 = dmax
        p1 = min(p1, p0 + (c1 - cur))
    return cur, c1, p0, p1


def _between(w, a, b):
    return w[(w["_date"] >= a) & (w["_date"] <= b)]


def growth_trend(w, weekly, fair, dmax=None):
    """صف لكل فترة من أول تاريخ لآخر تاريخ (الفترة اللي مفيهاش سدادات بتظهر بصفر)"""
    dmax = w["_date"].max() if dmax is None else dmax
    s, last, rows = _p_start(w["_date"], weekly).min(), _p_start(pd.Series([dmax]), weekly).iloc[0], []
    first = s
    while s <= last:
        a, b, pa, pb = growth_windows(s, dmax, weekly, fair)
        c, p = _between(w, a, b), _between(w, pa, pb)
        rows.append({"_s": s, "الفترة": _p_name(s, weekly), "إجمالي المبلغ": c["_amt"].sum(), "عدد السدادات": len(c),
                     "_g": growth_pct(c["_amt"].sum(), p["_amt"].sum()) if s > first else None,
                     "_gn": growth_pct(len(c), len(p)) if s > first else None})
        s = _p_shift(s, 1, weekly)
    return pd.DataFrame(rows)


def growth_by(cur, prev, col, name):
    a, b = cur.groupby(col)["_amt"].agg(["sum", "size"]), prev.groupby(col)["_amt"].agg(["sum", "size"])
    idx = a.index.union(b.index)
    a, b = a.reindex(idx, fill_value=0), b.reindex(idx, fill_value=0)
    t = pd.DataFrame({name: idx, "مبلغ الفترة السابقة": b["sum"].values, "مبلغ الفترة الحالية": a["sum"].values})
    t["فرق المبلغ"] = t["مبلغ الفترة الحالية"] - t["مبلغ الفترة السابقة"]
    t["_g"] = [growth_pct(c, p) for c, p in zip(t["مبلغ الفترة الحالية"], t["مبلغ الفترة السابقة"])]
    t["معدل النمو"] = [_g_txt(g, "جديد") for g in t["_g"]]
    t["سدادات السابقة"], t["سدادات الحالية"] = b["size"].values, a["size"].values
    return t.sort_values("فرق المبلغ", ascending=False).reset_index(drop=True).round(2)


def _growth_bars(t, name):
    """أعمدة الفرق: الزيادة لليسار بالأزرق والنقص لليمين بالأحمر"""
    d = t if len(t) <= 16 else pd.concat([t.head(8), t.tail(8)])
    d = d.iloc[::-1]
    ph = _is_phone()   # على الموبايل النسبة بس عشان الكلام ما يتقصش
    lab = lambda v, g: (_rtl(g) if g == "جديد" else _ltr(g)) if ph else _rtl(f"{_ltr(f'{v:+,.0f}')} (جديد)") if g == "جديد" else _ltr(f"{v:+,.0f} ({g})")
    fig = go.Figure(go.Bar(
        x=d["فرق المبلغ"], y=d[name], orientation="h", marker=dict(color=[SECONDARY if v >= 0 else BAD for v in d["فرق المبلغ"]]),
        text=[lab(v, g) for v, g in zip(d["فرق المبلغ"], d["معدل النمو"])],
        textposition="outside", cliponaxis=False, hovertemplate="%{y}: %{x:+,.0f}<extra></extra>"))
    hi, lo = max(d["فرق المبلغ"].max(), 0), min(d["فرق المبلغ"].min(), 0)
    span = (hi - lo) or 1
    fig = rtl_bars(style(fig, _row_h(len(d)), legend=False), 1)
    pad = 0.85 if hi and lo < -0.05 * hi else 0.66
    fig.update_xaxes(range=[hi + span * (pad if hi else 0.03), lo - span * (pad if lo else 0)], zeroline=True, zerolinecolor=GRAY)
    return fig


def _p_ticks(starts, weekly):
    """أسماء الفترات تحت الأعمدة: السنة بتتكتب مع أول شهر ومع يناير بس"""
    if weekly:
        return [f"{s:%m-%d}" for s in starts]
    return [_AR_MONTHS[s.month - 1] + (f"<br>{s.year}" if i == 0 or s.month == 1 else "") for i, s in enumerate(starts)]


def _money_lab(v):
    return f"{v / 1e6:,.2f}M" if v >= 1e6 else f"{v / 1e3:,.0f}K" if v >= 10000 else f"{v / 1e3:,.1f}K" if v >= 1000 else f"{v:,.0f}"


def _cat_axis(fig, starts, weekly):
    """المحور بالترتيب الزمني ومن غير ميل في الأسماء"""
    fig.update_xaxes(type="category", tickmode="array", tickvals=[f"{s:%Y-%m-%d}" for s in starts], ticktext=_p_ticks(starts, weekly), tickangle=0, showgrid=False, ticks="")
    return fig


def growth_fig(tr, weekly, part):
    """التحصيل لكل فترة وفوقه نسبة النمو. الفترة اللي لسه ما كملتش لونها فاتح"""
    v = tr.tail(6 if _is_phone() else 12)
    st_ = list(v["_s"])
    last = tr["_s"].iloc[-1]
    txt = [_money_lab(m) + ("" if pd.isna(p) else f'<br><span style="color:{SECONDARY if p >= 0 else BAD}"><b>{_ltr(_g_txt(p) if abs(p) < 100 else f"{p:+,.0f}%")}</b></span>')
           for m, p in zip(v["إجمالي المبلغ"], v["_g"])]
    fig = go.Figure(go.Bar(x=[f"{s:%Y-%m-%d}" for s in st_], y=v["إجمالي المبلغ"], text=txt, textposition="outside", cliponaxis=False, constraintext="none",
                           textfont=dict(size=11 if _is_phone() else 13), customdata=[_p_name(s, weekly) for s in st_],
                           marker=dict(color=[SKY if part and s == last else SECONDARY for s in st_]), hovertemplate="%{customdata}<br>%{y:,.0f}<extra></extra>"))
    fig = _cat_axis(vbar_clean(fig, v["إجمالي المبلغ"].max() * 1.1, 340), st_, weekly)
    fig.update_layout(bargap=0.6 if len(v) <= 4 else 0.4)
    return fig


def pay_period_fig(w, with_amount=True, h=340):
    """السدادات عبر الوقت: يوم بيوم لحد 45 يوم، وأسبوعي لحد 4 شهور، وبعد كده شهري. بيرجع (العنوان، الرسمة)
    with_amount=False: المبلغ الشهري ظاهر في رسمة النمو، فبنعرض العدد والمتوسط بدل التكرار"""
    d = w.dropna(subset=["_date"])
    if d.empty:
        return "السدادات عبر الوقت", style(go.Figure(), h, legend=False)
    d0, d1 = d["_date"].min(), d["_date"].max()
    span = (d1 - d0).days + 1
    grain = "day" if span <= 45 else "week" if span <= 124 else "month"
    weekly = grain == "week"
    key = d["_date"] if grain == "day" else _p_start(d["_date"], weekly)
    g = d.groupby(key)["_amt"].agg(["sum", "size"])
    idx = pd.date_range(g.index.min(), g.index.max(), freq={"day": "D", "week": "7D", "month": "MS"}[grain])
    g = g.reindex(idx, fill_value=0)
    if _is_phone() and grain == "month":
        g = g.tail(6)
    elif grain == "month":
        g = g.tail(12)
    avg = (g["sum"] / g["size"].where(g["size"] > 0)).fillna(0)
    count = ("عدد السدادات", g["size"], "{:,.0f}".format)
    if grain == "month" and not with_amount:
        title, panels = "عدد السدادات ومتوسط السداد لكل شهر", [count, ("متوسط السداد", avg, "{:,.0f}".format)]
    else:
        title = {"day": "السدادات يوم بيوم", "week": "السدادات أسبوع بأسبوع", "month": "السدادات شهر بشهر"}[grain]
        panels = [("المبلغ", g["sum"], _money_lab), count]
    starts = list(g.index)
    labels = grain != "day" and len(g) <= (9 if _is_phone() else 18)
    size = 12 if len(g) <= 12 and not _is_phone() else 10
    part = grain != "day" and d1 < _p_end(starts[-1], weekly)
    colors = [SKY if part and i == len(g) - 1 else SECONDARY for i in range(len(g))]
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, row_heights=[0.56, 0.44], vertical_spacing=0.16, subplot_titles=[_rtl(p[0]) for p in panels])
    for r, (name, v, f) in enumerate(panels, 1):
        fig.add_bar(x=[f"{s:%Y-%m-%d}" for s in starts], y=v, name=name, marker=dict(color=colors), row=r, col=1,
                    text=[f(q) for q in v] if labels else None, textposition="outside" if labels else None, cliponaxis=False, constraintext="none", textfont=dict(size=size), textangle=0,
                    customdata=[f"{s:%Y-%m-%d}" if grain == "day" else _p_name(s, weekly) for s in starts], hovertemplate="%{customdata}<br>" + name + ": %{y:,.0f}<extra></extra>")
        fig.update_yaxes(range=[0, max(v.max(), 1) * (1.28 if labels else 1.05)], row=r, col=1)
    fig = style(fig, h, legend=False)
    fig.update_layout(margin=dict(t=26), bargap=0.3)
    fig.update_annotations(font=dict(size=13, color=MUTED))
    fig.update_yaxes(ticks="", showticklabels=not labels, showgrid=not labels, nticks=4)
    if grain == "day":   # تاريخ كل كام يوم على حسب المساحة
        step = max(1, -(-len(starts) // (5 if _is_phone() else 8)))
        fig.update_xaxes(type="category", tickmode="array", tickvals=[f"{s:%Y-%m-%d}" for s in starts[::step]], ticktext=[f"{s:%m-%d}" for s in starts[::step]], tickangle=0, showgrid=False, ticks="")
    else:
        _cat_axis(fig, starts, weekly)
        fig.update_xaxes(tickfont=dict(size=10.5 if len(starts) > 8 else 12))
        if weekly and len(starts) > 9:
            fig.update_xaxes(tickvals=[f"{s:%Y-%m-%d}" for s in starts[::2]], ticktext=_p_ticks(starts[::2], True))
    return title, fig


def pay_tab_growth(w, dmax):
    """dmax = آخر تاريخ في الملف كله (مش آخر سداد للمحصل المختار)"""
    n_nodate = int(w["_date"].isna().sum())
    w = w.dropna(subset=["_date"])
    if w.empty:
        st.info("مفيش تواريخ سداد مقروءة، فمش ممكن نحسب النمو. راجع عمود التاريخ من (إعدادات الملف).")
        return
    ends = pd.concat([w["_date"], pd.Series([dmax])])
    n_m = _p_start(ends, False).nunique()
    if _p_start(ends, True).nunique() < 2 and n_m < 2:
        st.info("النمو محتاج فترتين على الأقل. ارفع ملف الشهر اللي قبله مع الملف الحالي في نفس خانة الرفع.")
        return
    explain("معدل النمو = (الفترة الحالية − الفترة السابقة) ÷ الفترة السابقة. بيمشي على فلتر المحصل والمحفظة، ومش بيتأثر بفلتر الفترة اللي فوق.")
    c1, c2, c3 = _cols([1.1, 1.5, 2.4])
    weekly = c1.selectbox("المقارنة", ["شهر بشهر", "أسبوع بأسبوع"], index=0 if n_m > 1 else 1, key="pay_g_grain") == "أسبوع بأسبوع"
    if not weekly and n_m < 2:
        st.info("الملف فيه شهر واحد بس. ارفع ملف الشهر اللي قبله معاه في نفس خانة الرفع، أو اختار (أسبوع بأسبوع).")
        return
    dmin = w["_date"].min()
    first, last = _p_start(w["_date"], weekly).min(), _p_start(pd.Series([dmax]), weekly).iloc[0]
    opts, s = [], last
    while s > first:
        opts.append(s)
        s = _p_shift(s, -1, weekly)
    cur = c2.selectbox("الفترة الحالية", opts, format_func=lambda x: _p_name(x, weekly), key=f"pay_g_cur_{int(weekly)}")
    unit = "الأسبوع" if weekly else "الشهر"
    fair = True
    if dmax < _p_end(last, weekly):
        fair = c3.checkbox(f"قارن بنفس عدد الأيام ({unit} الأخير لسه ما كملش)", value=True, key="pay_g_fair",
                           help=f"آخر سداد في الملف بتاريخ {dmax:%Y-%m-%d}. من غير الاختيار ده هيتقارن جزء من {unit} بـ{unit} السابق كله.")
    a, b, pa, pb = growth_windows(cur, dmax, weekly, fair)
    C, B = _between(w, a, b), _between(w, pa, pb)
    ca, ba = C["_amt"].sum(), B["_amt"].sum()
    g, gn = growth_pct(ca, ba), growth_pct(len(C), len(B))
    avg_c, avg_b = (ca / len(C) if len(C) else 0), (ba / len(B) if len(B) else 0)
    ga = growth_pct(avg_c, avg_b) if len(C) else None
    rng = lambda x, y: f"من {x.day}{'' if x.month == y.month else ' ' + _AR_MONTHS[x.month - 1]} إلى {y.day} {_AR_MONTHS[y.month - 1]}"
    col = lambda v: SECONDARY if v is None or v >= 0 else BAD

    if pa == first and (dmin - first).days > (0 if weekly else 2):
        st.warning(f"بيانات {_p_name(first, weekly)} بتبدأ من {dmin:%Y-%m-%d} مش من أول {unit}، فالنمو ممكن يطلع أعلى من الحقيقي.")
    if "__المصدر__" in w.columns and w["__المصدر__"].nunique() > 1:
        k = w[w["_debtor"] != ""].groupby(["_date", "_debtor", "_coll", "_amt"])["__المصدر__"].nunique()
        if (k > 1).any():
            st.warning(f"فيه {int((k > 1).sum()):,} سداد متكرر في أكتر من ملف (نفس التاريخ والمدين والمبلغ)، وده بيتحسب مرتين. اتأكد إن الملفات مش متداخلة.")
    if n_nodate:
        st.caption(f"{n_nodate:,} سداد من غير تاريخ مقروء، مش داخلين في حساب النمو.")

    kpi_row([
        dict(label="نمو المبلغ", value=_g_txt(g), color=col(g), sub=f'الفرق <b><bdi dir="ltr">{ca - ba:+,.0f}</bdi></b>'),
        dict(label="مبلغ الفترة الحالية", value=f"{ca:,.0f}", sub=rng(a, b)),
        dict(label="مبلغ الفترة السابقة", value=f"{ba:,.0f}", sub=rng(pa, pb)),
        dict(label="نمو عدد السدادات", value=_g_txt(gn), color=col(gn), sub=f"<b>{len(C):,}</b> مقابل <b>{len(B):,}</b>"),
        dict(label="نمو متوسط السداد", value=_g_txt(ga), color=col(ga), sub=f"<b>{avg_c:,.0f}</b> مقابل <b>{avg_b:,.0f}</b>"),
    ])

    tr = growth_trend(w, weekly, fair, dmax)
    part = fair and dmax < _p_end(last, weekly)
    f1 = growth_fig(tr, weekly, part)
    t = growth_by(C, B, "_coll", "المحصل")
    l, r = st.columns(2) if len(tr) <= 6 else (st.container(), st.container())
    with l, card("التحصيل ومعدل النمو " + ("لكل أسبوع" if weekly else "لكل شهر")):
        show(f1)
        if part:
            st.caption(f"العمود الفاتح لحد {dmax:%Y-%m-%d} بس، ونسبته مقارنة بنفس عدد الأيام من {unit} اللي قبله.")
    with r, card("مين زوّد التحصيل ومين قلّله؟"):
        show(_growth_bars(t, "المحصل"))

    done = tr.iloc[:-1] if dmax < _p_end(last, weekly) else tr
    if (dmin - first).days > (0 if weekly else 2):
        done = done.iloc[1:]
    notes = []
    if g is not None:
        import html as _h
        notes.append(f"التحصيل {'زاد' if g >= 0 else 'قلّ'} بنسبة <b>{abs(g):,.1f}%</b> عن الفترة السابقة، وعدد السدادات {'زاد' if gn >= 0 else 'قلّ'} بنسبة <b>{abs(gn):,.1f}%</b>.")
        up_, dn = t[t["فرق المبلغ"] > 0], t[t["فرق المبلغ"] < 0]
        if len(up_):
            q = up_.iloc[0]
            notes.append(f"أكبر زيادة: <b>{_h.escape(str(q['المحصل']))}</b> بفرق <b>{q['فرق المبلغ']:,.0f}</b>. عدد اللي زاد تحصيلهم <b>{len(up_)}</b> من <b>{len(t)}</b>.")
        if len(dn):
            q = dn.iloc[-1]
            notes.append(f"أكبر نقص: <b>{_h.escape(str(q['المحصل']))}</b> بفرق <b>{-q['فرق المبلغ']:,.0f}</b>.")
    if len(done) >= 3 and done["إجمالي المبلغ"].iloc[0] > 0:
        cg = ((done["إجمالي المبلغ"].iloc[-1] / done["إجمالي المبلغ"].iloc[0]) ** (1 / (len(done) - 1)) - 1) * 100
        notes.append(f"متوسط النمو المركّب على <b>{len(done)}</b> {'أسابيع' if weekly else 'شهور'} كاملة: <b>{_g_html(cg)}</b> لكل {'أسبوع' if weekly else 'شهر'}.")
    if notes:
        with card("ملاحظات"):
            notes_list(notes)

    sec("النمو لكل محصل", f"{_p_name(cur, weekly)} مقابل {_p_name(pa, weekly)}")
    ct = t.drop(columns="_g")
    df_view(ct, height=min(560, 60 + 36 * len(ct)))
    xl = lambda q: q.assign(**{"معدل النمو": q["_g"].astype(float).round(1)}).drop(columns="_g").rename(columns={"معدل النمو": "معدل النمو %"})
    out = {"النمو لكل محصل": xl(t)}
    if w["_port"].nunique() > 1:
        pt = growth_by(C, B, "_port", "المحفظة")
        sec("النمو لكل محفظة")
        df_view(pt.drop(columns="_g"))
        out["النمو لكل محفظة"] = xl(pt)
    tt = tr.assign(**{"نمو المبلغ": tr["_g"].map(_g_txt), "نمو العدد": tr["_gn"].map(_g_txt)}).drop(columns=["_s", "_g", "_gn"]).round(2)
    sec("كل الفترات")
    df_view(tt)
    out["كل الفترات"] = tt.assign(**{"نمو المبلغ": tr["_g"].astype(float).round(1), "نمو العدد": tr["_gn"].astype(float).round(1)}).rename(columns={"نمو المبلغ": "نمو المبلغ %", "نمو العدد": "نمو العدد %"})
    info = pd.DataFrame({"البند": ["الفترة الحالية", "الفترة السابقة", "نمو المبلغ", "نمو عدد السدادات", "نمو متوسط السداد"],
                         "القيمة": [f"{a:%Y-%m-%d} : {b:%Y-%m-%d}", f"{pa:%Y-%m-%d} : {pb:%Y-%m-%d}", _g_txt(g), _g_txt(gn), _g_txt(ga)]})
    download_btn("تحميل النمو Excel", {"ملخص النمو": info, **out}, f"EJADA_payments_growth_{datetime.today():%Y-%m-%d}.xlsx", "pay_g_dl", primary=False)


# ---------- التارجت (لكل محصل في الشهر) ----------
TG_COL = "التارجت"
TG_STATES = ["حقق التارجت", "ماشي على التارجت", "قريب", "محتاج متابعة", "من غير تارجت"]


def _tg_store(month):
    """تارجت كل محصل في الشهر ده: {اسم المحصل: المبلغ} (محفوظ طول ما البرنامج مفتوح)"""
    return st.session_state.setdefault("pay_targets", {}).setdefault(f"{month:%Y-%m}", {})


def target_result(w, month, cutoff, targets, today=None):
    """بيحسب تحقيق التارجت لحد تاريخ cutoff. اليوم المطلوب والمتوقع محسوبين بأيام الشهر كلها"""
    end = _p_end(month, False)
    cutoff = min(cutoff, end)
    today = pd.Timestamp(today or datetime.today()).normalize()
    closed = cutoff >= end or today > end   # الشهر خلص: مفيش متوقع ولا مطلوب يومي
    days, left = (cutoff - month).days + 1, (end - cutoff).days
    got = _between(w, month, cutoff).groupby("_coll")["_amt"].sum()
    rows = []
    for name in sorted(set(got.index) | {k for k, v in targets.items() if v}):
        tg, a = float(targets.get(name) or 0), float(got.get(name, 0))
        proj = a if closed else a / days * (days + left)
        pct, pp = (a / tg * 100, proj / tg * 100) if tg else (None, None)
        state = (TG_STATES[4] if not tg else TG_STATES[0] if pct >= 100 else TG_STATES[1] if pp >= 100
                 else TG_STATES[2] if pp >= 80 else TG_STATES[3])
        rows.append({"المحصل": name, TG_COL: tg, "المبلغ المحصّل": a, "نسبة التحقيق %": pct, "مبلغ المتبقي": max(tg - a, 0),
                     "المطلوب في اليوم (مبلغ)": 0 if closed or not left else max(tg - a, 0) / left, "المبلغ المتوقع آخر الشهر": proj, "الحالة": state})
    t = pd.DataFrame(rows)
    if t.empty:
        return None
    if closed:
        t = t.drop(columns=["المطلوب في اليوم (مبلغ)", "المبلغ المتوقع آخر الشهر"])
    has = t[t[TG_COL] > 0]
    if has.empty:
        return None
    t = pd.concat([has.sort_values("نسبة التحقيق %", ascending=False), t[t[TG_COL] == 0]], ignore_index=True)
    tg, a = has[TG_COL].sum(), has["المبلغ المحصّل"].sum()
    return dict(t=t, has=has, target=tg, got=a, pct=a / tg * 100, rest=max(tg - a, 0), closed=closed, left=left, cutoff=cutoff, month=month,
                proj=None if closed else a / days * (days + left), need=None if closed or not left else max(tg - a, 0) / left,
                other=t.loc[t[TG_COL] == 0, "المبلغ المحصّل"].sum(), n_other=int((t[TG_COL] == 0).sum()))


def target_fig(r):
    """شريط لكل محصل: المسار الفاتح = 100% من التارجت، والأزرق = اللي اتحقق"""
    d = r["has"].sort_values("نسبة التحقيق %").tail(20)
    mx = max(100, d["نسبة التحقيق %"].max())
    colors = {TG_STATES[0]: PRIMARY, TG_STATES[1]: SECONDARY, TG_STATES[2]: SKY, TG_STATES[3]: BAD}
    fig = go.Figure()
    fig.add_bar(x=[100] * len(d), y=d["المحصل"], orientation="h", marker=dict(color=_T["tint"], line=dict(color=LINE, width=1)), showlegend=False, hoverinfo="skip")
    for s in TG_STATES[:4]:
        q = d[d["الحالة"] == s]
        if len(q):
            fig.add_bar(x=q["نسبة التحقيق %"], y=q["المحصل"], orientation="h", name=s, marker=dict(color=colors[s]),
                        customdata=q[["المبلغ المحصّل", TG_COL]].values, hovertemplate="%{y}: %{x:.1f}%<br>%{customdata[0]:,.0f} / %{customdata[1]:,.0f}<extra></extra>")
    fig.add_scatter(x=[max(100, v) for v in d["نسبة التحقيق %"]], y=d["المحصل"], mode="text", text=[_ltr(f"{v:.0f}% ") for v in d["نسبة التحقيق %"]],
                    textposition="middle left", showlegend=False, hoverinfo="skip", cliponaxis=False)
    fig = style(fig, _row_h(len(d)) + 40)
    fig.update_layout(barmode="overlay", yaxis=dict(categoryorder="array", categoryarray=list(d["المحصل"])))
    fig = rtl_bars(fig, mx, 1.22)
    if len(d) < 4:
        fig.update_layout(bargap=0.75 if len(d) == 1 else 0.6)
    return fig


def target_notes(r):
    import html as _h
    esc = lambda x: _h.escape(str(x))
    m, has = _p_name(r["month"], False), r["has"]
    out = [f"تارجت {m}: اتحقق <b>{r['pct']:,.1f}%</b> (<b>{r['got']:,.0f}</b> من <b>{r['target']:,.0f}</b>)" + (f"، وفاضل <b>{r['rest']:,.0f}</b>." if r["rest"] else ".")]
    if r["proj"] is not None and r["pct"] < 100:
        out.append(f"بالمعدل الحالي الشهر هيقفل على <b>{r['proj']:,.0f}</b> (<b>{r['proj'] / r['target'] * 100:,.1f}%</b> من التارجت)"
                   + (f"، والمطلوب <b>{r['need']:,.0f}</b> في اليوم لمدة <b>{r['left']}</b> يوم." if r["need"] else "."))
    done, late = has[has["الحالة"] == TG_STATES[0]], has[has["الحالة"] == TG_STATES[3]].sort_values("نسبة التحقيق %")
    out.append(f"حقق التارجت <b>{len(done)}</b> من <b>{len(has)}</b> محصل" + (": " + "، ".join(esc(x) for x in done["المحصل"].head(5)) + "." if len(done) else "."))
    if len(late):
        out.append(f"محتاجين متابعة: <b>{'، '.join(esc(x) for x in late['المحصل'].head(5))}</b>" + (f" و{len(late) - 5} غيرهم." if len(late) > 5 else "."))
    return out


def _tg_read(up, names):
    """بيقرا شيت التارجت ويطابق الأسماء مع أسماء السدادات. بيرجع (القاموس، أسماء مالهاش سدادات)"""
    d, _s = load_table(up.getvalue(), up.name, ("محصل", "collector", "target", "تارجت", "مستهدف", "هدف"))
    ct = pick(d, [TG_COL, "Target", "المستهدف", "الهدف"], ["تارجت", "target", "مستهدف", "هدف"])
    cn = pick(d, ["المحصل", "Collector", "اسم المحصل", "Sales Person", "Agent"], ["محصل", "collector", "sales person", "agent", "اسم", "name"])
    if ct is None or cn is None or ct == cn:
        raise ValueError("لازم الشيت يكون فيه عمود (المحصل) وعمود (التارجت)")
    known, out = {norm_ar(n): n for n in names}, {}
    for n, v in zip(d[cn], to_num(d[ct])):
        n = short_name(n)
        if n and n.lower() != "nan" and pd.notna(v) and v > 0:
            n = known.get(norm_ar(n), n)
            out[n] = out.get(n, 0) + float(v)
    if not out:
        raise ValueError("مفيش مبالغ تارجت مقروءة في الشيت")
    return out, [n for n in out if n not in names]


def pay_tab_target(w, sel_c, port_on):
    """w = كل السدادات قبل فلاتر الفترة والمحصل والمحفظة"""
    w = w.dropna(subset=["_date"])
    if w.empty:
        st.info("مفيش تواريخ سداد مقروءة، فمش ممكن نحسب التارجت.")
        return
    explain("اكتب تارجت كل محصل في الجدول أو ارفعه في شيت فيه عمودين: المحصل، التارجت. النتيجة بتتحسب على طول.")
    dmax = w["_date"].max()
    months = sorted(_p_start(w["_date"], False).unique(), reverse=True)
    c1, c2, c3 = _cols([1.2, 1.2, 2.4])
    month = pd.Timestamp(c1.selectbox("الشهر", months, format_func=lambda x: _p_name(pd.Timestamp(x), False), key="pay_tg_month"))
    val, ver = _tg_store(month), st.session_state.setdefault("pay_tg_ver", 0)
    names = sorted(w["_coll"].unique())

    up = c3.file_uploader("شيت التارجت (اختياري)", type=["xlsx", "xls", "csv"], key="pay_tg_file")
    if up is not None and st.session_state.get("pay_tg_done") != getattr(up, "file_id", up.name):
        st.session_state["pay_tg_done"] = getattr(up, "file_id", up.name)
        try:
            new, unknown = _tg_read(up, names)
            val.clear()
            val.update(new)
            st.session_state["pay_tg_ver"] = ver = ver + 1
            st.session_state["pay_tg_unknown"] = unknown
        except Exception as e:
            st.session_state["pay_tg_unknown"] = []
            st.error(f"شيت التارجت مش بيتقري: {e}")
    if up is not None and st.session_state.get("pay_tg_unknown"):
        st.warning("الأسماء دي في شيت التارجت ومالهاش سدادات بنفس الاسم: " + "، ".join(st.session_state["pay_tg_unknown"][:8]) + ". راجع كتابة الاسم.")

    def _fill():
        v = st.session_state.get("pay_tg_all") or 0
        for n in names:
            val[n] = float(v)
        st.session_state["pay_tg_ver"] += 1
    with _pop(c2, "نفس التارجت للكل"):
        st.number_input("تارجت كل محصل", min_value=0, step=5000, key="pay_tg_all")
        st.button("طبّق على كل المحصلين", on_click=_fill, key="pay_tg_fill")

    key = f"pay_tg_ed_{month:%Y%m}_{ver}_{'|'.join(names)}"
    if key not in st.session_state:   # القيم المحفوظة بترجع لو خرجت من الصفحة ورجعت
        allnames = names + [n for n in val if n not in names]
        st.session_state["pay_tg_base"] = pd.DataFrame({"المحصل": allnames, TG_COL: [val.get(n) or 0 for n in allnames]}).astype({TG_COL: "float64"})
    base = st.session_state["pay_tg_base"]
    left, right = st.columns([1, 1.9])
    with left, card(f"تارجت {_p_name(month, False)}"):
        ed = st.data_editor(base, key=key, hide_index=True, disabled=["المحصل"], height=38 + 35 * min(len(base), 14), column_order=[TG_COL, "المحصل"],
                            column_config={TG_COL: st.column_config.NumberColumn(TG_COL, min_value=0, step=1, format="localized" if _ver() >= (1, 43) else None)}, **_W)
        st.caption("دوس مرتين على الخانة واكتب المبلغ.")
    val.clear()
    val.update({n: float(v) for n, v in zip(ed["المحصل"], ed[TG_COL]) if pd.notna(v) and v > 0})

    show_t = {n: v for n, v in val.items() if not sel_c or n in sel_c}
    r = target_result(w[w["_coll"].isin(sel_c)] if sel_c else w, month, dmax, show_t)
    with right:
        if r is None:
            empty_state("لسه مفيش تارجت للشهر ده", "اكتب مبلغ قدام أي محصل، ونسبة التحقيق هتظهر هنا.")
            return
        with card(f"نسبة تحقيق التارجت لحد {r['cutoff'].day} {_AR_MONTHS[month.month - 1]}"):
            show(target_fig(r), "pay_tg_fig")
    if port_on:
        st.caption("التارجت بيتحسب على كل محافظ المحصل، فمش بيتأثر بفلتر المحفظة.")
    k = [dict(label="نسبة تحقيق التارجت", value=f"{r['pct']:,.1f}%", bar=r["pct"], sub=f"<b>{len(r['has'])}</b> محصل ليهم تارجت"),
         dict(label="مبلغ التارجت", value=f"{r['target']:,.0f}"),
         dict(label="المبلغ المحصّل", value=f"{r['got']:,.0f}"),
         dict(label="المبلغ المتبقي", value=f"{r['rest']:,.0f}")]
    if not r["closed"]:
        k += [dict(label="مبلغ مطلوب في اليوم", value=f"{r['need'] or 0:,.0f}", sub=f"فاضل <b>{r['left']}</b> يوم بعد آخر سداد"),
              dict(label="المبلغ المتوقع آخر الشهر", value=f"{r['proj']:,.0f}", sub=f"<b>{r['proj'] / r['target'] * 100:,.1f}%</b> من التارجت", color=SECONDARY if r["proj"] >= r["target"] else BAD)]
    kpi_row(k)
    if r["n_other"]:
        st.caption(f"{r['n_other']} محصل من غير تارجت حصّلوا {r['other']:,.0f}، ومش محسوبين في نسبة التحقيق.")
    with card("ملاحظات"):
        notes_list(target_notes(r))
    sec("تفاصيل التارجت لكل محصل")
    t = r["t"].round({c: 1 if "%" in c else 0 for c in r["t"].columns})
    df_view(t.assign(**{"نسبة التحقيق %": t["نسبة التحقيق %"].map(lambda v: "" if pd.isna(v) else f"{v:,.1f}%")}), height=min(560, 60 + 36 * len(t)))
    with st.expander("معنى الحالات", expanded=False):
        notes_list([f"<b>{TG_STATES[0]}</b>: وصل 100% أو أكتر.", f"<b>{TG_STATES[1]}</b>: بالمعدل الحالي هيوصل للتارجت قبل آخر الشهر.",
                    f"<b>{TG_STATES[2]}</b>: متوقع يقفل بين 80% و100%.", f"<b>{TG_STATES[3]}</b>: متوقع يقفل على أقل من 80%.",
                    "المتوقع والمطلوب في اليوم محسوبين على كل أيام الشهر، بما فيها الإجازات."])
    download_btn("تحميل نتيجة التارجت Excel", {"نتيجة التارجت": t}, f"EJADA_payments_target_{month:%Y-%m}.xlsx", "pay_tg_dl", primary=False)
    st.caption("التارجت محفوظ طول ما الصفحة مفتوحة. الشيت اللي بتحمّله تقدر ترفعه تاني المرة الجاية في خانة شيت التارجت.")


def pay_report_extra(w_all, w_g, end, sel_c, port_on):
    """النمو والتارجت بتوع آخر شهر في الفترة المختارة، للتقرير"""
    d = w_g.dropna(subset=["_date"])
    d = d[d["_date"] <= end]
    out = {}
    if d.empty:
        return out
    month = _p_start(pd.Series([end]), False).iloc[0]
    if _p_start(d["_date"], False).min() < month:
        a, b, pa, pb = growth_windows(month, end, False, True)
        C, B = _between(d, a, b), _between(d, pa, pb)
        g = growth_pct(C["_amt"].sum(), B["_amt"].sum())
        if g is not None:
            out["g"] = dict(g=g, gn=growth_pct(len(C), len(B)), a=a, b=b, pa=pa, pb=pb, tr=growth_trend(d, False, True, end), t=growth_by(C, B, "_coll", "المحصل"), month=month,
                            part=end < _p_end(month, False))
    if not port_on:
        tg = {n: v for n, v in _tg_store(month).items() if not sel_c or n in sel_c}
        wt = w_all.dropna(subset=["_date"])
        r = target_result(wt[wt["_coll"].isin(sel_c)] if sel_c else wt, month, end, tg)
        if r:
            out["r"] = r
    return out


def payments_page():
    inject_css()
    with _ctrl_box():
        c_up, c_set, c_exc = _cols([3.2, 1.1, 1.1])
        files = c_up.file_uploader("ارفع ملف/ملفات السدادات (Excel / CSV)", type=["xlsx", "xls", "csv"],
                                 accept_multiple_files=True, key="dash_pay_files")
        if not files:
            empty_state("ارفع شيت السدادات", "هيتم استبعاد (Archive / PIM / Missing Documents / Hold) تلقائيًا — وبيتعرف على أعمدة المحصل والتاريخ والمبلغ لوحده")
            return
        frames = []
        for f in files:
            try:
                d, _sh = load_table(f.getvalue(), f.name, PAY_KW)
                d["__المصدر__"] = f.name
                frames.append(d)
            except Exception as e:
                st.error(f"تعذر قراءة {f.name}: {e}")
        if not frames:
            return
        raw = pd.concat(frames, ignore_index=True, sort=False)

        auto = {k: pick(raw, ex, ct, exc) for k, _, ex, ct, exc in PAY_FIELDS}
        with _pop(c_set, "إعدادات الملف"):
            st.markdown("**الأعمدة المكتشفة** (عدّلها لو في غلط)")
            opts = ["— لا يوجد —"] + [c for c in raw.columns if c != "__المصدر__"]
            cols3 = st.columns(3)
            colmap = {}
            for i, (k, label, *_r) in enumerate(PAY_FIELDS):
                idx = opts.index(auto[k]) if auto[k] in opts else 0
                v = cols3[i % 3].selectbox(label, opts, index=idx, key=f"dash_pay_map_{k}")
                colmap[k] = None if v == "— لا يوجد —" else v
            st.markdown("**الاستبعاد**")
            port_cols = [colmap["portfolio"]] if colmap["portfolio"] else []
            names_sel, extra, req = exclusion_ui(raw, port_cols, colmap["collector"], "dash_pay", boxed=False)
            drop_nonpos = st.checkbox("استبعاد المبالغ الصفر / السالبة (مرتجعات)", value=True, key="dash_pay_nonpos")
        missing = [lab for k, lab in (("amount", "مبلغ السداد"), ("collector", "المحصل"), ("date", "تاريخ السداد")) if not colmap[k]]
        if missing:
            st.error("لازم أعرف الأعمدة دي: " + "، ".join(missing) + " — اضبطها من (إعدادات الملف).")
            return
        kept, excluded, rep = apply_exclusions(raw, port_cols, colmap["collector"], names_sel, extra, req)
        _sum_slot = st.container()
        with _sum_slot:
            exclusion_summary(len(raw), len(kept), rep, c_exc)
        if kept.empty:
            st.warning("مفيش صفوف بعد الاستبعاد.")
            return
        w, n_bad = prepare_payments(kept, colmap, drop_nonpos)
        if n_bad:
            st.caption(f"{n_bad:,} صف مبلغه فاضي أو صفر أو سالب" + (" — اتشالوا من التحليل." if drop_nonpos else "."))
        if w.empty:
            st.warning("مفيش سدادات صالحة بعد الاستبعاد.")
            return

        f1, f2, f3 = st.columns(3)
        _colls = sorted(w["_coll"].unique())
        w_all, sel_p = w, []
        w_g = w   # بيانات النمو: من غير فلتر الفترة عشان الفترة السابقة تفضل موجودة
        if w["_date"].notna().any():
            dmin, dmax = w["_date"].min().date(), w["_date"].max().date()
            rng = f1.date_input("الفترة", value=(dmin, dmax), min_value=dmin, max_value=dmax, key="dash_pay_rng")
            if isinstance(rng, (tuple, list)) and len(rng) == 2:
                w = w[(w["_date"] >= pd.Timestamp(rng[0])) & (w["_date"] <= pd.Timestamp(rng[1]))]
        sel_c = f2.multiselect("المحصل", _colls, default=[], key="dash_pay_colls", placeholder="كل المحصلين")
        if sel_c:
            w, w_g = w[w["_coll"].isin(sel_c)], w_g[w_g["_coll"].isin(sel_c)]
        if w["_port"].nunique() > 1:
            sel_p = f3.multiselect("المحفظة", sorted(w["_port"].unique()), default=[], key="dash_pay_ports", placeholder="كل المحافظ")
            if sel_p:
                w, w_g = w[w["_port"].isin(sel_p)], w_g[w_g["_port"].isin(sel_p)]
        if w.empty:
            st.warning("لا توجد بيانات بعد الفلاتر.")
            return

    ct = pay_collector_table(w)
    t1, tt, tg, t2, t3 = st.tabs(["التقرير", "التارجت", "النمو", "المحصلين", "التفاصيل"])
    with tt:   # بيتنفذ الأول عشان التقرير ياخد التارجت بعد آخر تعديل
        pay_tab_target(w_all, sel_c, bool(sel_p))
    with t1:
        end = w["_date"].max()
        if w_g["_date"].notna().any() and end == w_g["_date"].max():
            end = w_all["_date"].max()   # آخر يوم في الملف، مش آخر سداد للمحصل المختار
        pay_tab_report(w, ct, pay_report_extra(w_all, w_g, end, sel_c, bool(sel_p)) if pd.notna(end) else None)
    with tg:
        pay_tab_growth(w_g, w_all["_date"].max())
    with t2:
        pay_tab_collectors(ct)
    with t3:
        pay_tab_details(w)


# ===================== ⑨ تنظيف أرقام الهواتف =====================
PHONE_OUT = "الرقم المظبوط"
_AR_NUM = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def clean_number(value):
    """بترجع (الرقم المظبوط أو "0"، سبب الرفض)"""
    if pd.isna(value):
        return "0", "الخلية فاضية"
    # الأرقام العربية (٠٥٥) تتحول لإنجليزي، و.0 اللي Excel بيزودها تتشال
    text = re.sub(r"^(\s*\d+)\.0+\s*$", r"\1", str(value).translate(_AR_NUM))
    digits = re.sub(r"\D", "", text)
    if not digits:
        return "0", "الخلية فاضية"
    last9 = digits[-9:]
    if len(last9) < 9:
        return "0", "أقل من 9 أرقام"
    if max(last9.count(ch) for ch in set(last9)) >= 8:
        return "0", "رقم وهمي (متكرر)"
    if last9[0] != "5":
        return "0", "مش بيبدأ بـ 5"
    return last9, ""


@st.cache_data(show_spinner=False)
def _phone_sheets(file_bytes):
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


@st.cache_data(show_spinner=False)
def _phone_read(file_bytes, sheet):
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, dtype=str)


def phone_page():
    up = st.file_uploader("ملف Excel فيه عمود الأرقام", type=["xlsx", "xls"], key="phone_file")
    with st.expander("قواعد التنظيف", expanded=False):
        notes_list([
            "بيشيل أي رموز أو حروف أو مسافات، وياخد آخر <b>9</b> أرقام من ناحية اليمين.",
            "الصف بيتشال لو الخلية فاضية، أو الرقم أقل من <b>9</b> أرقام، أو مش بيبدأ بـ <b>5</b>.",
            "الصف بيتشال لو فيه رقم واحد متكرر <b>8</b> مرات أو أكتر (زي 500000000).",
            f"الناتج بينزل في عمود جديد اسمه <b>{PHONE_OUT}</b>، وباقي الأعمدة زي ما هي.",
        ])
    if not up:
        empty_state("ارفع ملف الأرقام", "البرنامج هيقترح عمود الأرقام، وأنت تأكده قبل التنظيف.")
        return
    data = up.getvalue()
    try:
        sheets = _phone_sheets(data)
        c1, c2 = st.columns(2)
        sheet = c1.selectbox("الشيت", sheets, key="phone_sheet") if len(sheets) > 1 else sheets[0]
        df = _phone_read(data, sheet)
    except Exception as e:
        st.error(f"الملف مش بيتقري: {e}")
        return
    if df.empty:
        st.warning("الشيت ده فاضي. اختار شيت تاني أو ارفع ملف فيه بيانات.")
        return
    cols = list(df.columns)
    guess = next((c for words in (("phone", "depitor"), ("mobile", "جوال", "موبايل", "هاتف", "تليفون"))
                  for c in cols if any(w_ in str(c).lower() for w_ in words)), cols[0])
    col = (c2 if len(sheets) > 1 else c1).selectbox("عمود الأرقام", cols, index=cols.index(guess), key="phone_col")
    if not run_button("ابدأ التنظيف", up, "btn_phone"):
        return

    res = [clean_number(v) for v in df[col]]
    out = df.copy()
    out[PHONE_OUT] = [r[0] for r in res]
    why = pd.Series([r[1] for r in res], index=df.index)
    good = out[why == ""].reset_index(drop=True)
    bad = df[why != ""].copy()
    bad["سبب الاستبعاد"] = why[why != ""]

    kpi_row([
        dict(label="إجمالي الصفوف", value=f"{len(df):,}"),
        dict(label="أرقام صحيحة", value=f"{len(good):,}", sub=f"<b>{rpct(len(good), len(df))}%</b> من الملف", bar=rpct(len(good), len(df)), color=GOOD),
        dict(label="صفوف اتشالت", value=f"{len(bad):,}", sub=f"<b>{rpct(len(bad), len(df))}%</b> من الملف", bar=rpct(len(bad), len(df)), color=BAD),
    ])
    if len(good):
        download_btn("تحميل الملف بعد التنظيف", {"نتيجة": good}, "ارقام_مظبوطة.xlsx", key="phone_dl")
    else:
        st.warning("مفيش ولا رقم صحيح في العمود ده. اتأكد إنك مختار عمود الأرقام الصح.")
    if len(bad):
        with card("سبب استبعاد الصفوف"):
            r = bad["سبب الاستبعاد"].value_counts().rename_axis("s").reset_index(name="n")
            show(hbar(r, "s", "n", SECONDARY, h=max(120, 40 * len(r) + 24)))
    t1, t2 = st.tabs([f"الصفوف الصحيحة ({len(good):,})", f"الصفوف اللي اتشالت ({len(bad):,})"])
    with t1:
        df_show(good, height=460)
    with t2:
        if len(bad):
            df_show(bad, height=460)
            download_btn("تحميل الصفوف اللي اتشالت", {"المستبعد": bad}, "ارقام_مستبعدة.xlsx", key="phone_dl_bad", primary=False)
        else:
            st.caption("مفيش صفوف اتشالت.")


# ===================== ⑩ ظبط شيت الإسناد =====================
ASG_PHONE_DEFAULT = "0500000000"
ASG_TRAFFIC, ASG_NAJM = "مرور NO", "نجم NO"
_DEB = r"d[ei]+[bp]\w*t\w*r|ديبيتور|سائق"
_TEL = r"phone|mobile|tel|جوال|هاتف|موبايل|تليفون"
_INS = r"insured|مؤمن|مومن"
# (المفتاح، الاسم، لازم يطابق كل دول، وما يطابقش ده)
ASG_FIELDS = [
    ("type", "نوع المطالبة", [r"نوع.*(مطالب|طالب)|claim.*type|type.*claim"], None),
    ("drv_id", "هوية السائق (Debitor)", [_DEB], _TEL + r"|name|اسم|type|نوع|رخص|address|عنوان|رقم السائق"),
    ("drv_ph", "جوال السائق (Debitor Phone)", [_DEB, _TEL + r"|رقم السائق"], r"هوي|name|اسم"),
    ("ins_id", "هوية المؤمن", [_INS, r"هوي|\bid\b|identity"], _TEL),
    ("ins_ph", "رقم المؤمن (الجوال)", [_INS, _TEL + r"|رقم"], r"هوي|\bid\b|identity|name|اسم|وثيق|policy|مطالب|claim"),
    ("amount", "مبلغ المطالبة", [r"مبلغ|amount|قيمه المطالب"], r"مسدد|مدفوع|paid|متبقي"),
    ("acc", "رقم الحادث", [r"حادث|accident", r"رقم|\bno\b|num|#"], r"تاريخ|date|نوع|مكان|مدين|سبب"),
    ("acdate", "تاريخ الحادث", [r"تاريخ.*حادث|accident.*date|date.*accident"], r"هجري|hijri"),
    ("traffic", ASG_TRAFFIC, [r"مرور|traffic", r"\bno\b|رقم"], r"تاريخ|date|حادث"),
    ("najm", ASG_NAJM, [r"نجم|najm", r"\bno\b|رقم"], r"تاريخ|date|حادث"),
]
# أعمدة قالب الرفع اللي بتتملي لوحدها لو موجودة في الشيت
ASG_EXTRA = [
    ("acct", "رقم الحساب", [r"^رقم الحساب$|account n"], None),
    ("opp", "opportunity", [r"opportunity"], None),
    ("pct", "نسبة الخطأ", [r"نسبه.*خطا"], None),
    ("car3", "سيارة الطرف الثالث", [r"سياره.*(ثالث|رجوع)"], None),
    ("plate3", "لوحة الطرف الثالث", [r"لوحه.*(ثالث|رجوع)"], None),
    ("carI", "سيارة المؤمن", [r"سياره.*مؤمن"], None),
    ("plateI", "لوحة المؤمن", [r"لوحه.*مؤمن"], None),
    ("debt", "أصل المديونية", [r"اصل.*مديوني"], None),
    ("adate", "تاريخ الاسناد", [r"تاريخ.*اسناد"], None),
    ("cno", "رقم المطالبة من الشركة", [r"رقم المطالبه.*(شركه|الام)"], None),
    ("pfn", "Portfolio Name", [r"portfolio name"], None),
    ("pfs", "Portfolio Sector", [r"portfolio sector"], None),
    ("pf", "Portfolio", [r"^portfolio$"], None),
    ("sp", "salesperson", [r"sales ?person"], None),
    ("team", "Sales Teams", [r"sales teams?"], None),
]
# بيانات كل شركة في قالب الرفع: (Portfolio، Portfolio Name، Portfolio Sector، Sales Teams)
ASG_COMPANIES = {
    "سايكو": ("سايكو", "Insurance II سايكو", "التامين", "saico"),
    "شركة تانية": ("", "", "التامين", ""),
}


def _asg_norm(x):
    x = re.sub(r"[أإآ]", "ا", str(x)).replace("ة", "ه").replace("ى", "ي").replace("ـ", "")
    return re.sub(r"[\s_./\\-]+", " ", x).strip().lower()


def asg_guess(headers, fields=None, used=()):
    """بيقترح العمود المناسب لكل حقل (رقم العمود أو None)"""
    out, used = {}, set(used)
    names = [_asg_norm(h) for h in headers]
    for key, _lab, must, avoid in fields or ASG_FIELDS:
        hit = next((i for i, n in enumerate(names) if i not in used and all(re.search(m, n) for m in must)
                    and not (avoid and re.search(avoid, n))), None)
        out[key] = hit
        if hit is not None:
            used.add(hit)
    return out


def _asg_blank(v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return True
    return str(v).replace("\u00a0", " ").strip().lower() in ("", "-", "–", "—", "nan", "none", "null", "n/a", "#n/a")


def _asg_text(v):
    """نص نضيف: أرقام إنجليزي، من غير مسافات زيادة ولا .0 بتاعة Excel"""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).translate(_AR_NUM).replace("\u00a0", " ").strip()
    t = re.sub(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069]", "", t)
    return re.sub(r"^(\d+)\.0+$", r"\1", t)


def asg_phone(v):
    """بيرجع الجوال بصيغة 0xxxxxxxxx (10 أرقام) أو None لو مش مظبوط"""
    def one(t):
        d = re.sub(r"\D", "", t).lstrip("0")
        if d.startswith("966") and len(d) > 9:
            d = d[3:].lstrip("0")
        return "0" + d if len(d) == 9 else None
    t = _asg_text(v)
    # لو الخلية فيها أكتر من رقم ناخد أول رقم مظبوط
    return one(t) or next((p for p in map(one, re.split(r"[/\\,;،|\n]+", t)) if p), None)


def asg_id(v):
    """بيرجع الهوية لو 10 أرقام بالظبط، غير كده None"""
    t = re.sub(r"[\s-]", "", _asg_text(v))
    return t if re.fullmatch(r"[0-9]{10}", t) else None


def _date_parts(v):
    """بيفك التاريخ المكتوب كنص لتلات أرقام، أو None"""
    m = re.match(r"^(\d{1,4})\s*[/\-.\\]\s*(\d{1,2})\s*[/\-.\\]\s*(\d{1,4})(?:[\sT].*)?$", _asg_text(v)) if isinstance(v, str) else None
    return tuple(map(int, m.groups())) if m else None


def asg_day_first(values):
    """التواريخ النصية في العمود: يوم/شهر ولا شهر/يوم؟ True / False، أو None لو مفيش دليل"""
    parts = [p for p in map(_date_parts, values) if p and p[0] <= 31]
    day, month = sum(p[0] > 12 for p in parts), sum(p[1] > 12 for p in parts)
    return None if day == month else day > month


def asg_date(v, day_first):
    """بيرجع (تاريخ حقيقي أو None، ملاحظة)"""
    if hasattr(v, "year"):
        return datetime(v.year, v.month, v.day), ""
    if isinstance(v, (int, float)) or re.fullmatch(r"\d{5}", _asg_text(v)):   # رقم Excel التسلسلي
        n = float(_asg_text(v))
        return ((pd.Timestamp(1899, 12, 30) + pd.Timedelta(days=int(n))).to_pydatetime(), "") if 20000 < n < 80000 else (None, "مش تاريخ مفهوم، اتساب زي ما هو")
    p = _date_parts(v)
    if not p:
        t = pd.to_datetime(_asg_text(v), errors="coerce") if re.search(r"[A-Za-z]{3}", _asg_text(v)) else pd.NaT
        return (None, "مش تاريخ مفهوم، اتساب زي ما هو") if pd.isna(t) else (datetime(t.year, t.month, t.day), "")
    a, b, c_ = p
    msg = ""
    if a > 31:
        y, m, d = a, b, c_
    else:
        y = c_ + 2000 if c_ < 100 else c_
        if a > 12 or b > 12:
            d, m = (a, b) if a > 12 else (b, a)
        else:
            d, m = (a, b) if day_first is not False else (b, a)
            if day_first is None and a != b:
                msg = "التاريخ نص وممكن يتقري بطريقتين، اتحسب يوم/شهر. راجعه"
    if 1300 <= y < 1600:
        return None, "تاريخ هجري، اتساب زي ما هو"
    try:
        return datetime(y, m, d), msg
    except ValueError:
        return None, "تاريخ غير صحيح، اتساب زي ما هو"


def asg_type(v):
    n = _asg_norm(v)
    if "رجوع" in n:
        return "حق رجوع"
    if "افراد" in n or n == "فرد" or re.search(r"طرف.*(ثالث|تالت)", n):
        return "افراد"
    return None


@st.cache_data(show_spinner=False)
def asg_read(file_bytes, sheet):
    """بيقرا الشيت زي ما هو ويحدد صف العناوين لوحده. بيرجع (العناوين، الصفوف، رقم صف العناوين)"""
    if file_bytes[:2] == b"PK":
        # شيتات الإسناد ساعات بيبقى فيها مليون صف فاضي تحت البيانات، فبنقف بعد 1000 صف فاضي ورا بعض
        from openpyxl import load_workbook
        ws = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)[sheet]
        rows, idle = [], 0
        for r in ws.iter_rows(values_only=True):
            idle = idle + 1 if all(x is None for x in r) else 0
            if idle > 1000:
                break
            rows.append(list(r))
        width = max((len(r) for r in rows), default=0)
        raw = pd.DataFrame([r + [None] * (width - len(r)) for r in rows], dtype=object)
    else:
        raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None, dtype=object)
    if raw.empty:
        return [], raw, 0
    # صف العناوين = أكتر صف في أول 15 صف بيتعرف على أعمدة الإسناد
    score = [sum(x is not None for x in asg_guess(["" if _asg_blank(c) else c for c in raw.iloc[i]]).values())
             for i in range(min(15, len(raw)))]
    h = int(np.argmax(score)) if max(score) >= 2 else 0
    body = raw.iloc[h + 1:]
    body = body[~body.apply(lambda r: all(_asg_blank(x) for x in r), axis=1)] if len(body) else body
    keep = [j for j in raw.columns if not _asg_blank(raw.iat[h, j]) or not body[j].map(_asg_blank).all()]
    heads = ["" if _asg_blank(raw.iat[h, j]) else str(raw.iat[h, j]) for j in keep]
    body = body[keep]
    body.columns = range(len(keep))
    return heads, body, h


@st.cache_data(show_spinner=False)
def asg_process(heads, body, cmap, drop_bad_id, drop_bad_phone, extra=None, conf=None):
    """تطبيق قواعد الإسناد. بيرجع (العناوين، الجاهز، المستبعد، المراجعة، عدد التعديلات لكل قاعدة)"""
    heads, df = list(heads), body.copy().astype(object)
    c = dict(cmap)
    for key, name in (("traffic", ASG_TRAFFIC), ("najm", ASG_NAJM)):
        if c.get("acc") is not None and c.get(key) is None:
            c[key] = len(heads)
            df[c[key]] = None
            heads.append(name)
    log, review, drop = {}, [], {}
    x, conf = {k: v for k, v in (extra or {}).items() if v is not None}, conf or {}

    def hit(rule, n=1):
        if n:
            log[rule] = log.get(rule, 0) + n

    def note(i, field, val, msg):
        review.append({"رقم الصف في الملف": i + 1, "العمود": field, "القيمة الأصلية": "" if _asg_blank(val) else _asg_text(val), "الملاحظة": msg})

    label = {k: lab for k, lab, _m, _a in ASG_FIELDS}

    def each(key, fn):
        if c.get(key) is not None:
            df[c[key]] = pd.Series([fn(i, v) for i, v in df[c[key]].items()], index=df.index, dtype=object)

    def f_type(i, v):
        if _asg_blank(v):
            note(i, label["type"], v, "نوع المطالبة فاضي")
            return v
        t = asg_type(v)
        if t is None:
            note(i, label["type"], v, "نوع غير معروف، اتساب زي ما هو")
            return v
        hit("توحيد نوع المطالبة", int(t != str(v)))
        return t

    def f_id(key, blank):
        def f(i, v):
            if _asg_blank(v):
                hit(f"{label[key]}: فاضي اتحط -", int(blank == "-"))
                return blank
            t = asg_id(v)
            if t:
                return t
            if drop_bad_id:
                drop.setdefault(i, []).append(f"{label[key]} مش 10 أرقام ({_asg_text(v)})")
                return v
            note(i, label[key], v, "مش 10 أرقام، الخانة اتفرّغت")
            hit(f"{label[key]}: قيمة غلط اتشالت")
            return blank
        return f

    def f_phone(key):
        def f(i, v):
            if _asg_blank(v):
                hit(f"{label[key]}: فاضي اتحط {ASG_PHONE_DEFAULT}")
                return ASG_PHONE_DEFAULT
            t = asg_phone(v)
            if t is None:
                if drop_bad_phone:
                    drop.setdefault(i, []).append(f"{label[key]} طوله غلط ({_asg_text(v)})")
                    return v
                note(i, label[key], v, f"طول الرقم غلط، اتحط {ASG_PHONE_DEFAULT}")
                hit(f"{label[key]}: رقم غلط اتحط {ASG_PHONE_DEFAULT}")
                return ASG_PHONE_DEFAULT
            if t[1] != "5":
                note(i, label[key], v, "طوله صح بس مش بيبدأ بـ 05، اتساب زي ما هو")
            hit(f"{label[key]}: اتظبطت الصيغة", int(t != _asg_text(v)))
            return t
        return f

    def f_amount(i, v):
        if _asg_blank(v):
            hit("مبلغ المطالبة: فاضي اتحط 0")
            note(i, label["amount"], v, "المبلغ فاضي، اتحط 0. كمّله لو معاك")
            return 0
        if isinstance(v, str):
            t = re.sub(r"[,٬\s]|ريال|ر\.س\.?|sar|sr", "", _asg_text(v).replace("٫", "."), flags=re.I)
            try:
                x = float(t)
                return int(x) if x.is_integer() else x
            except ValueError:
                note(i, label["amount"], v, "المبلغ مش رقم، اتساب زي ما هو")
        return v

    each("type", f_type)
    each("drv_id", f_id("drv_id", None))
    each("ins_id", f_id("ins_id", "-"))
    each("drv_ph", f_phone("drv_ph"))
    each("ins_ph", f_phone("ins_ph"))
    each("amount", f_amount)

    # التواريخ: تاريخ Excel حقيقي (زي دالة DATE) بصيغة شهر/يوم/سنة
    for j, name in ((c.get("acdate"), "تاريخ الحادث"), (x.get("adate"), "تاريخ الاسناد")):
        if j is None:
            continue
        first, vals = asg_day_first([v for v in df[j] if isinstance(v, str)]), []
        for i, v in df[j].items():
            if _asg_blank(v):
                if name == "تاريخ الحادث":
                    note(i, name, v, "تاريخ الحادث فاضي")
                vals.append(None if name == "تاريخ الحادث" else v)   # تاريخ الحادث الفاضي بيفضل فاضي حتى لو مكتوب فيه -
                continue
            t, msg = asg_date(v, first)
            if msg:
                note(i, name, v, msg)
            elif t and t.date() > datetime.today().date():
                note(i, name, f"{t:%m/%d/%Y}", "التاريخ في المستقبل، راجع اليوم والشهر")
            vals.append(t or v)
            hit(f"{name}: اتكتب شهر/يوم/سنة", int(t is not None))
        df[j] = pd.Series(vals, index=df.index, dtype=object)

    if c.get("acc") is not None:
        cols = {k: df[c[k]].tolist() for k in ("traffic", "najm")}
        for pos, (i, v) in enumerate(df[c["acc"]].items()):
            if _asg_blank(v):
                note(i, label["acc"], v, "رقم الحادث فاضي")
                continue
            t = _asg_text(v)
            k = "traffic" if t[0].isdigit() else ("najm" if t[0].isalpha() else None)
            if k is None:
                note(i, label["acc"], v, "مش بيبدأ برقم ولا حرف، ما اتوزّعش")
                continue
            old = cols[k][pos]
            if not _asg_blank(old) and _asg_text(old) != t:
                note(i, label[k], old, f"كان فيه رقم مختلف، واتكتب مكانه رقم الحادث {t}")
            cols[k][pos] = v if isinstance(v, int) else t
            hit(f"رقم الحادث اتنقل لـ {label[k]}")
        for k, vals in cols.items():
            df[c[k]] = pd.Series(vals, index=df.index, dtype=object)

    # ---- أعمدة قالب الرفع ----
    def fill(key, values, rule, only_blank=True):
        """بيملا العمود بالقيم (سلسلة أو قيمة ثابتة)"""
        if key not in x:
            return
        old = df[x[key]]
        new = values if isinstance(values, pd.Series) else pd.Series([values] * len(df), index=df.index, dtype=object)
        take = ~new.map(_asg_blank) & (old.map(_asg_blank) if only_blank else True)
        df[x[key]] = old.where(~take, new)
        hit(rule, int(take.sum()))

    if "pct" in x:
        def f_pct(v):
            if isinstance(v, (int, float)) and not pd.isna(v) and 0 < v <= 1:
                return int(round(v * 100)) if abs(v * 100 - round(v * 100)) < 1e-9 else v * 100
            return v
        new = df[x["pct"]].map(f_pct).astype(object)
        hit("نسبة الخطأ: اتحولت من 1 لـ 100", int(sum(a is not b and a != b for a, b in zip(new, df[x["pct"]]))))
        df[x["pct"]] = new
    if "car3" in x:
        fill("carI", df[x["car3"]], "سيارة المؤمن: اتنقلت من سيارة الطرف الثالث")
    if "plate3" in x:
        fill("plateI", df[x["plate3"]], "لوحة المؤمن: اتنقلت من لوحة الطرف الثالث")
    if "opp" in x:
        fill("cno", df[x["opp"]], "رقم المطالبة من الشركة: اتنقل من opportunity")
        dup = df[x["opp"]].map(lambda v: "" if _asg_blank(v) else _asg_text(v))
        for i in dup[dup.ne("") & dup.duplicated(keep=False)].index:
            note(i, "opportunity", df.at[i, x["opp"]], "الرقم متكرر في الشيت")
    if "debt" in x and c.get("amount") is not None:
        for i, (a, b) in enumerate(zip(df[x["debt"]], df[c["amount"]])):
            if not _asg_blank(a) and a != b:
                note(df.index[i], "أصل المديونية", a, f"كان مختلف عن مبلغ المطالبة، واتوحّد على {b}")
        fill("debt", df[c["amount"]], "أصل المديونية = مبلغ المطالبة", only_blank=False)
    if "adate" in x:
        got = df[x["adate"]][~df[x["adate"]].map(_asg_blank)]
        if len(got):
            fill("adate", got.value_counts().index[0], "تاريخ الاسناد: الفاضي خد تاريخ باقي الشيت")
    for key, name in (("pf", "Portfolio"), ("pfn", "Portfolio Name"), ("pfs", "Portfolio Sector"), ("team", "Sales Teams")):
        fill(key, conf.get(key) or None, f"{name}: اتملى")
    # باقي الخانات الفاضية = -  (ما عدا هوية السائق وتاريخ الحادث، ورقم الحساب والمحصل اللي بيتملوا يدوي)
    by_hand = {c.get("drv_id"), c.get("acdate"), x.get("acct"), x.get("sp")}
    for j in df.columns:
        if j not in by_hand:
            m = df[j].map(_asg_blank)
            hit("خانات فاضية اتحط فيها -", int((m & df[j].map(lambda x: str(x).strip() != "-")).sum()))
            df[j] = df[j].where(~m, "-")

    bad = [i in drop for i in df.index]
    ready = df[[not b for b in bad]]
    excl = body[bad].copy()
    excl.insert(0, "سبب", [" + ".join(drop[i]) for i in excl.index])
    excl.insert(0, "صف", [i + 1 for i in excl.index])
    gone = {i + 1 for i in drop}
    review = pd.DataFrame([r for r in review if r["رقم الصف في الملف"] not in gone],
                          columns=["رقم الصف في الملف", "العمود", "القيمة الأصلية", "الملاحظة"])
    text_cols = [c[k] for k in ("drv_id", "ins_id", "drv_ph", "ins_ph") if c.get(k) is not None]
    if "acct" in x:
        text_cols.append(x["acct"])
    return heads, ready, excl, review, log, text_cols


@st.cache_data(show_spinner=False)
def asg_excel(sheets):
    """sheets: [(الاسم، العناوين، الجدول، أعمدة النص)] — بيكتب العناوين الأصلية زي ما هي"""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    wb.remove(wb.active)
    for name, heads, d, text_cols in sheets:
        ws = wb.create_sheet(name)
        ws.append(list(heads))
        for cell in ws[1]:
            cell.font = Font(bold=True)
        txt = {list(d.columns).index(t) for t in text_cols}
        for r, row in enumerate(d.itertuples(index=False, name=None), 2):
            for j, v in enumerate(row):
                if v is None or (not isinstance(v, str) and pd.isna(v)):
                    continue
                if j in txt:   # نص عشان الصفر اللي في الأول ما يضيعش
                    v = _asg_text(v)
                cell = ws.cell(r, j + 1)
                cell.value = v.to_pydatetime() if isinstance(v, pd.Timestamp) else v
                if isinstance(v, str):
                    cell.data_type = "s"
                if j in txt:
                    cell.number_format = "@"
                elif hasattr(v, "year"):
                    # صيغة Excel رقم 14 = "تاريخ" الأساسية (نفس اللي دالة DATE بتطلعها)، مش صيغة مخصصة
                    cell.number_format = "mm-dd-yy" if not (getattr(v, "hour", 0) or getattr(v, "minute", 0)) else "m/d/yy h:mm"
        for j, h in enumerate(heads, 1):
            ws.column_dimensions[get_column_letter(j)].width = min(40, max(12, len(str(h)) + 4))
        ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _asg_view(heads, d):
    """نسخة للعرض: عناوين غير مكررة ونصوص موحّدة"""
    seen, names = {}, []
    for h in heads:
        h = str(h) or "(بدون عنوان)"
        seen[h] = seen.get(h, 0) + 1
        names.append(h if seen[h] == 1 else f"{h} ({seen[h]})")
    def show_val(v):
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            return ""
        return f"{v:%m/%d/%Y}" if hasattr(v, "year") else _asg_text(v)
    v = d.map(show_val) if hasattr(d, "map") else d.applymap(show_val)
    v.columns = names
    return v.reset_index(drop=True)


def assign_page():
    up = st.file_uploader("شيت الإسناد", type=["xlsx", "xls"], key="asg_file")
    with st.expander("قواعد الظبط", expanded=False):
        notes_list([
            "أي خانة فاضية بيتحط فيها <b>-</b>، ما عدا هوية السائق وتاريخ الحادث بيفضلوا فاضيين، ورقم الحساب والمحصل بتملاهم بنفسك.",
            "نوع المطالبة: طرف ثالث بتبقى <b>افراد</b>، فيفضل نوعين بس: افراد وحق رجوع.",
            "هوية السائق وهوية المؤمن لازم <b>10</b> أرقام، وغير كده القيمة بتتشال والصف بيفضل.",
            f"الجوالات: بيتشال 966 والأصفار من الأول، ولازم يفضل 9 أرقام، وبعدها يتضاف 0. الفاضي بيبقى <b>{ASG_PHONE_DEFAULT}</b>.",
            "تاريخ الحادث وتاريخ الاسناد بيتكتبوا تاريخ Excel حقيقي بصيغة <b>شهر/يوم/سنة</b>.",
            "مبلغ المطالبة الفاضي بيبقى <b>0</b>، وأصل المديونية بيبقى زي مبلغ المطالبة.",
            "نسبة الخطأ بتتكتب <b>100</b> بدل 1، و<b>50</b> بدل 0.5.",
            "سيارة ولوحة المؤمن بيتاخدوا من سيارة ولوحة الطرف الثالث، ورقم المطالبة من الشركة بيتاخد من opportunity.",
            f"رقم الحادث اللي بيبدأ برقم بيتحط في <b>{ASG_TRAFFIC}</b>، واللي بيبدأ بحرف بيتحط في <b>{ASG_NAJM}</b>.",
        ])
    if not up:
        empty_state("ارفع شيت الإسناد", "هتراجع الأعمدة اللي البرنامج اتعرف عليها، وبعدها تحمّل الملف الجاهز.")
        return
    data = up.getvalue()
    try:
        sheets = _phone_sheets(data)
        sheet = st.selectbox("الشيت", sheets, key="asg_sheet") if len(sheets) > 1 else sheets[0]
        heads, body, hrow = asg_read(data, sheet)
    except Exception as e:
        st.error(f"الملف مش بيتقري: {e}")
        return
    if not len(body):
        st.warning("الشيت ده مفيهوش صفوف. اختار شيت تاني أو ارفع ملف فيه بيانات.")
        return

    guess = asg_guess(heads)
    must = [k for k, *_ in ASG_FIELDS if k not in ("traffic", "najm")]
    missing = [lab for k, lab, *_ in ASG_FIELDS if k in must and guess[k] is None]
    cmap = {}
    fid = str(getattr(up, "file_id", up.name)) + str(sheet)
    with st.expander("الأعمدة المكتشفة (راجعها قبل الظبط)", expanded=True):
        opts = [None] + list(range(len(heads)))
        grid = st.columns(3)
        for n, (k, lab, *_r) in enumerate(ASG_FIELDS):
            none_txt = "هيتضاف عمود جديد" if k in ("traffic", "najm") else "— لا يوجد —"
            cmap[k] = grid[n % 3].selectbox(
                lab, opts, index=0 if guess[k] is None else guess[k] + 1, key=f"asg_{k}_{fid}",
                format_func=lambda j, t=none_txt: t if j is None else (heads[j] or f"عمود {j + 1} (بدون عنوان)"))
    if missing:
        st.warning("أعمدة ما اتعرفتش عليها: " + "، ".join(missing) + ". اختارها من فوق، وإلا القاعدة بتاعتها مش هتتطبق.")
    extra = asg_guess(heads, ASG_EXTRA, [j for j in cmap.values() if j is not None])
    used = [j for j in cmap.values() if j is not None]
    if len(used) != len(set(used)):
        st.error("فيه عمود مختار مرتين. كل حقل لازم يكون له عمود لوحده.")
        return
    o1, o2 = st.columns(2)
    bad_id = o1.radio("لو الهوية مش 10 أرقام", ["سيب الصف وفرّغ الخانة", "استبعد الصف كله"], key="asg_bad_id", horizontal=True)
    bad_ph = o2.radio("لو طول الجوال غلط", [f"حط {ASG_PHONE_DEFAULT}", "استبعد الصف كله"], key="asg_bad_ph", horizontal=True)
    conf = {}
    if any(extra[k] is not None for k in ("pf", "pfn", "pfs", "team")):
        with card("بيانات قالب الرفع"):
            g1, g3, g4, g5, g6 = st.columns(5)
            comp = g1.selectbox("الشركة", list(ASG_COMPANIES), key="asg_comp")
            pf, pfn, pfs, team = ASG_COMPANIES[comp]
            conf["pf"] = g3.text_input("Portfolio", pf, key=f"asg_pf_{comp}").strip()
            conf["pfn"] = g4.text_input("Portfolio Name", pfn, key=f"asg_pfn_{comp}").strip()
            conf["pfs"] = g5.text_input("Portfolio Sector", pfs, key=f"asg_pfs_{comp}").strip()
            conf["team"] = g6.text_input("Sales Teams", team, key=f"asg_team_{comp}").strip()
    if not run_button("اظبط الشيت", up, "btn_assign"):
        return

    heads2, ready, excl, review, log, txt = asg_process(
        heads, body, cmap, bad_id.startswith("استبعد"), bad_ph.startswith("استبعد"), extra, conf)
    n = len(body)
    kpi_row([
        dict(label="إجمالي الصفوف", value=f"{n:,}"),
        dict(label="صفوف جاهزة", value=f"{len(ready):,}", sub=f"<b>{rpct(len(ready), n)}%</b> من الشيت", bar=rpct(len(ready), n), color=GOOD),
        dict(label="صفوف مستبعدة", value=f"{len(excl):,}", sub=f"<b>{rpct(len(excl), n)}%</b> من الشيت", bar=rpct(len(excl), n), color=BAD),
        dict(label="ملاحظات للمراجعة", value=f"{len(review):,}", sub="قيم غريبة محتاجة عينك", color=WARN),
    ])
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if extra["acct"] is not None or extra["sp"] is not None:
        st.caption("رقم الحساب والمحصل (salesperson) سايبينهم زي ما هم عشان تملاهم بنفسك قبل الرفع.")
    ex_heads = ["رقم الصف في الملف", "سبب الاستبعاد"] + list(heads)
    if len(ready):
        st.download_button("تحميل الملف بعد الظبط", asg_excel([("Sheet1", heads2, ready, txt)]), "اسناد_بعد_التظبيط.xlsx",
                           mime=mime, key="asg_dl", type="primary", **_DL, **_W)
    else:
        st.warning("مفيش صفوف جاهزة. راجع اختيار الأعمدة فوق.")
    logd = pd.DataFrame(sorted(log.items(), key=lambda x: -x[1]), columns=["التعديل", "العدد"])
    t1, t2, t3, t4 = st.tabs([f"الجاهز ({len(ready):,})", f"المستبعد ({len(excl):,})", f"للمراجعة ({len(review):,})", "اللي اتعدّل"])
    with t1:
        df_show(_asg_view(heads2, ready.head(500)), height=460)
        if len(ready) > 500:
            st.caption(f"المعروض أول 500 صف، والملف فيه الـ {len(ready):,} كلهم.")
    with t2:
        if len(excl):
            df_show(_asg_view(ex_heads, excl), height=460)
        else:
            st.caption("مفيش صفوف مستبعدة.")
    with t3:
        if len(review):
            df_show(review, height=460)
        else:
            st.caption("مفيش ملاحظات.")
    with t4:
        if len(logd):
            df_show(logd)
        else:
            st.caption("الشيت كان مظبوط ومحتاجش تعديل.")
    if len(excl) or len(review):
        out = [(nm, list(h), d, []) for nm, h, d in (("المستبعد", ex_heads, excl), ("للمراجعة", review.columns, review), ("التعديلات", logd.columns, logd)) if len(d)]
        st.download_button("تحميل المستبعد والملاحظات", asg_excel(out), "اسناد_مراجعة.xlsx", mime=mime, key="asg_dl2", **_DL, **_W)


LN_NOANS, LN_CLOSED, LN_WRONG, LN_BLANK, LN_OK = ("لا يرد / بريد صوتي", "الرقم مغلق / غير متاح", "رقم خاطئ / لا يوجد رقم",
                                                  "إفادة فارغة / غير مفهومة", "فيها تواصل")
LN_ASK = "محتاجة قراءة"
LN_BAD = [LN_NOANS, LN_CLOSED, LN_WRONG, LN_BLANK]
_LN_WRONG = re.compile(r"لا ?ي?خص|مو ?رقم|ليس للعميل|ليس رقم|غير مستعمل|غير مستخدم|خارج الخدمه|غير صحيح|رقم (?:الجوال )?(?:خطا|خاط|غلط)|(?:الرقم|رقمه) (?:خطا|خاط|غلط)|غلطان|غلطلان"
                       r"|(?:لا يوجد|لايوجد|مافي|ما في|مفيش|بدون) (?:اي )?(?:رقم|ارقام)|اللذي طلبته|الذي طلبته")
_LN_CLOSED = re.compile(r"مغلق|مقفل|مفصول|مقطوع|غير متاح|خارج التغطيه|لا ?يمكن الاتصال|فصل الخط|مغل?وق")
_LN_NOANS = re.compile(r"(?:لا|لم|ما|لن|ال|ولا) ?(?:يتم )?[يت]رد(?!د)|(?:عدم|بدون|لم يتم|لا يوجد|لايوجد) (?:ال)?رد|(?:ما ?رد(?:وا|و|ت)?|لا ?رد)(?!\w)|بريد ?(?:ال)?صو|مشغول|(?<!\w)رن(?!\w)|يرن|لم يجب|لا ?يجيب"
                       r"|يقفل|مبلك|حظر|يتعذر|لم يتم الوصول|لم اتوصل")
_LN_TALK = re.compile(r"وعد|واعد|بيسدد|هيسدد|سيسدد|سوف يسدد|يسدد|هيدفع|بيدفع|سيدفع|سوف يدفع|رافض|رفض|يرفض|ينكر|لا يعترف|افاد|قال|يقول|طلب|اعترض|تم ابلاغ|تم اشعار العميل|تم التفاهم|متجاوب"
                      r"|تم التواصل|تم الرد|رد العميل|تواصلت مع|تم التوصل|كلمت|تم الشرح|سدد|تم السداد|تقسيط|جدول|اقساط|مهله")
_LN_STRONG = re.compile(r"وعد|واعد|سيسدد|هيسدد|بيسدد|رافض|يرفض|طلب|يقول|افاد")
_LN_PEND = re.compile(r"سيتم|بيتم|سوف|جاري|غدا?(?!\w)|ارسال|اشعار|نواقص|الاعاده|البحث|مراجعه|متابعه|انتظار")


def last_note_type(text):
    """نوع آخر إفادة من نصها. الكلام اللي البرنامج مش فاهمه بيروح (محتاجة قراءة) ومش بيتحسب على حد"""
    t = re.sub(r"\s+", " ", norm_ar(text)).strip()
    if not t or t in ("nan", "none") or not re.search(r"[\u0621-\u064Aa-z]{2}", t):
        return LN_BLANK
    if _LN_STRONG.search(t) and not _LN_WRONG.search(t):   # وعد أو رفض أو طلب = العميل اتكلم
        return LN_OK
    if _LN_CLOSED.search(t) and not re.search("لا ?ي?خص", t):
        return LN_CLOSED
    if _LN_WRONG.search(t):
        return LN_WRONG
    if _LN_NOANS.search(t):
        return LN_NOANS
    if _LN_TALK.search(t) and not re.match("سيتم|بيتم|سوف|لم يتم", t):
        return LN_OK
    return LN_BLANK if _LN_PEND.search(t) or len(t.split()) < 2 else LN_ASK


# ===================== مصداقية الإفادات: آخر إفادة مقابل الحالة في المحفظة =====================
TR_MAIN = "لم يتم التوصل للعميل"
TR_RECS = [
    "إعادة تصنيف فورية: أي حالة «إيجابي» آخر إفادة فيها رقم مغلق أو خاطئ أو لا يرد أو إفادة غير مفهومة تُنقل إلى «لم يتم الوصول» حتى تعكس المحفظة الواقع.",
    "لا يرد / بريد صوتي: محاولات في أوقات مختلفة مع رسالة واتساب، ثم البحث عن رقم بديل إن استمر عدم الرد.",
    "الأرقام المغلقة: محاولة الاتصال في أوقات مختلفة خلال 3 أيام، ثم البحث عن رقم بديل.",
    "الأرقام الخاطئة أو غير الموجودة: تُحوَّل فوراً للبحث عن أرقام بديلة (نزيل) بدل إعادة الاتصال على نفس الرقم.",
    "الإفادات غير المفهومة: إعادة كتابتها خلال 24 ساعة (من ردّ؟ ماذا قال؟ الموعد القادم؟).",
    "إعادة إصدار التقرير أسبوعياً ومتابعة انخفاض هذه الحالات لكل موظف.",
]
_TR_INFO = [   # بيانات إضافية من المحفظة لو موجودة
    ("Opportunity", ["Opportunity", "رقم الفرصة"], ["opportunity"]),
    ("اسم العميل", ["اسم العميل", "Customer Name", "Debitor Name", "Customer", "Debitor", "Debtor", "المدين"], ["اسم العميل", "customer name", "debitor", "debtor", "اسم المدين"]),
    ("تاريخ الحادث", ["تاريخ الحادث", "Accident Date", "Date of Accident"], ["تاريخ الحادث", "accident date"]),
    ("تاريخ الإسناد", ["تاريخ الإسناد", "تاريخ الاسناد", "Assign Date", "Assignment Date"], ["تاريخ الاسناد", "assign date", "assignment date"]),
]


def positive_default(states):
    """الحالات اللي معناها إن العميل اتكلم أو اتبلّغ، بما فيها الواتساب"""
    def ok(s):
        t = norm_ar(s)
        return state_group(s) in ("وعد", "رفض", "كلام") or ("ابلاغ" in t and "لم يتم" not in t)
    return [s for s in states if ok(s)]


def positive_column(df):
    """عمود التصنيف الجاهز لو المحفظة فيها (إيجابي)"""
    for c in df.columns:
        if df[c].dtype == object or str(df[c].dtype).startswith("str"):
            if df[c].dropna().astype(str).map(norm_ar).isin(["ايجابي", "ايجابيه", "positive"]).any():
                return c
    return None


def last_note_rows(pf, cols, w, key, is_pos):
    """صف لكل حالة إيجابية في المحفظة: آخر إفادة ونوعها وعدد المتابعات"""
    k = pf[key[1]].map(norm_id)
    a = w[(w[key[2]] != "") & w[key[2]].isin(set(k))]
    a = a.sort_values("_dt", kind="stable", na_position="first")
    g = a.groupby(key[2])
    last, cnt = g[["_coll", "_notes", "_dt"]].last(), g.size()
    last["_notes"] = a.drop_duplicates(key[2], keep="last").set_index(key[2])["_notes"]   # last() بيتخطى الفاضي
    p = pd.DataFrame({"الموظف الحالي": pf[cols["sales"]].map(short_name), key[0]: k, "الحالة": pf[cols["sub"]].astype(str).str.strip()})[is_pos]
    kk = k[is_pos]
    p["المبلغ"] = to_num(pf[cols["net"]])[is_pos].fillna(0) if cols["net"] else 0.0
    p["كاتب آخر إفادة"] = kk.map(last["_coll"]).fillna("")
    p["آخر إفادة"] = kk.map(last["_notes"]).fillna("")
    types = {t: last_note_type(t) for t in p["آخر إفادة"].unique()}
    p["تصنيف الإفادة"] = p["آخر إفادة"].map(types)
    p["عدد المتابعات"] = kk.map(cnt).fillna(0).astype(int)
    p["آخر متابعة"] = kk.map(last["_dt"])
    p.loc[p["عدد المتابعات"] == 0, "تصنيف الإفادة"] = "مفيش متابعات"
    for name, ex, ct in _TR_INFO:
        c = pick(pf, ex, ct)
        if c and c not in (key[1], cols["sales"], cols["sub"]) and name != key[0]:
            v = pf[c][is_pos]
            p[name] = to_dt(v) if name.startswith("تاريخ") else v.astype(str).where(v.notna(), "")
    order = ["الموظف الحالي", "كاتب آخر إفادة", key[0], "Opportunity", "اسم العميل", "الحالة", "المبلغ", "آخر إفادة", "تصنيف الإفادة", "عدد المتابعات",
             "تاريخ الحادث", "تاريخ الإسناد", "آخر متابعة"]
    return p[[c for c in order if c in p.columns]].reset_index(drop=True)


def last_note_table(r, total):
    """جدول الموظفين بنفس أعمدة التقرير"""
    b = r[r["تصنيف الإفادة"].isin(LN_BAD)]
    pos, g = r.groupby("الموظف الحالي").size(), b.groupby("الموظف الحالي")
    t = pd.DataFrame({"إجمالي حالاته": total, "حالاته الإيجابية": pos}).fillna(0).astype(int)
    t[TR_MAIN] = g.size()
    t["النسبة %"] = t[TR_MAIN] / t["حالاته الإيجابية"].where(t["حالاته الإيجابية"] > 0) * 100
    for x in LN_BAD:
        t[x] = b[b["تصنيف الإفادة"] == x].groupby("الموظف الحالي").size()
    t["المبلغ"] = g["المبلغ"].sum()
    t["متوسط عدد المتابعات"] = g["عدد المتابعات"].mean()
    t["آخر إفادة من موظف آخر"] = b[b["كاتب آخر إفادة"] != b["الموظف الحالي"]].groupby("الموظف الحالي").size()
    t = t.fillna(0)
    ints = [TR_MAIN, *LN_BAD, "آخر إفادة من موظف آخر"]
    t[ints] = t[ints].astype(int)
    return t[t["حالاته الإيجابية"] > 0].rename_axis("الموظف").reset_index().sort_values([TR_MAIN, "النسبة %"], ascending=False).reset_index(drop=True)


def last_note_excel(t, b, title, to, day):
    """نفس شكل تقرير الحالات الإيجابية: صفحة التقرير بمعادلات، وصفحة البيانات"""
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    navy, blue, tot = (PatternFill("solid", fgColor=c) for c in ("1F3864", "D9E1F2", "F2F2F2"))
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    F = lambda sz=10, bold=False, color="000000": Font(name="Arial", size=sz, bold=bold, color=color)
    mid = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
    right = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
    safe = lambda v: "'" + v if isinstance(v, str) and v[:1] in "=+@" else v
    wb = Workbook()
    ws, wd = wb.active, wb.create_sheet("البيانات")
    ws.title = "التقرير"
    for x in (ws, wd):
        x.sheet_view.rightToLeft = True
    # البيانات
    cols = list(b.columns)
    for j, c in enumerate(cols, 1):
        h = wd.cell(1, j, c)
        h.font, h.fill, h.alignment, h.border = F(bold=True, color="FFFFFF"), navy, mid, box
        wd.column_dimensions[L(j)].width = {"آخر إفادة": 55, "اسم العميل": 30, "الحالة": 24, "الموظف الحالي": 24, "كاتب آخر إفادة": 24, "تصنيف الإفادة": 24, "آخر متابعة": 18}.get(c, 16)
    for i, row in enumerate(b.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            v = None if v is None or (not isinstance(v, str) and pd.isna(v)) else v.to_pydatetime() if isinstance(v, pd.Timestamp) else v.item() if hasattr(v, "item") else v
            c = wd.cell(i, j, safe(v))
            c.font, c.border, c.alignment = F(), box, right
            if cols[j - 1] == "المبلغ":
                c.number_format = "#,##0.00"
            elif cols[j - 1] == "آخر متابعة":
                c.number_format = "yyyy-mm-dd hh:mm"
            elif cols[j - 1].startswith("تاريخ"):
                c.number_format = "mm-dd-yy"
    wd.freeze_panes, n = "A2", len(b) + 1
    wd.auto_filter.ref = f"A1:{L(len(cols))}{n}"
    rng = lambda c: f"البيانات!${L(cols.index(c) + 1)}$2:${L(cols.index(c) + 1)}${n}"
    emp, typ, amt, cnt = rng("الموظف الحالي"), rng("تصنيف الإفادة"), rng("المبلغ"), rng("عدد المتابعات")
    # التقرير
    W = 14   # آخر عمود N

    def band(r, text, sz=12, fill=navy, color="FFFFFF", h=22):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=W)
        c = ws.cell(r, 2, text)
        c.font, c.alignment, ws.row_dimensions[r].height = F(sz, True, color), mid, h
        if fill:
            for j in range(2, W + 1):
                ws.cell(r, j).fill = fill

    def put(r, j, v, fmt=None, bold=False, fill=None, al=mid):
        c = ws.cell(r, j, v)
        c.font, c.border, c.alignment = F(bold=bold), box, al
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill

    band(1, title, 16, h=30)
    band(2, (f"إلى: {to}  ·  " if to else "") + f"تاريخ التقرير: {day:%d/%m/%Y}", 10, h=20)
    r0, r1 = 15, 14 + len(t)
    T = r1 + 1
    band(4, f'="حالات مصنّفة «إيجابي» وآخر إفادة فيها لا تثبت التواصل: "&TEXT(F{T},"#,##0")&" مطالبة من أصل "&TEXT(E{T},"#,##0")&" حالة إيجابية، بمبلغ "&TEXT(L{T},"#,##0")&" ريال"',
         12, None, "C00000", 34)
    band(6, "توزيع الحالات حسب نوع آخر إفادة")
    for j, h in enumerate(["#", "نوع آخر إفادة", "عدد الحالات", "النسبة", "المبلغ", "النسبة من المبلغ"], 2):
        put(7, j, h, bold=True, fill=blue)
    for i, x in enumerate(LN_BAD):
        r = 8 + i
        put(r, 2, i + 1)
        put(r, 3, x, al=right)
        put(r, 4, f"=COUNTIFS({typ},C{r})", "#,##0")
        put(r, 5, f"=IF($D$12=0,0,D{r}/$D$12)", "0.0%")
        put(r, 6, f"=SUMIFS({amt},{typ},C{r})", "#,##0")
        put(r, 7, f"=IF($F$12=0,0,F{r}/$F$12)", "0.0%")
    put(12, 2, None, fill=tot)
    put(12, 3, "الإجمالي", bold=True, fill=tot)
    for c, f_ in zip("DEFG", ("#,##0", "0.0%", "#,##0", "0.0%")):
        put(12, ord(c) - 64, f"=SUM({c}8:{c}11)", f_, True, tot)
    band(13, "الموظفين")
    heads = ["#", "الموظف", "إجمالي حالاته", "حالاته الإيجابية", "إيجابية بدون تواصل مثبت", "النسبة من حالاته الإيجابية", *LN_BAD, "المبلغ", "متوسط مبلغ المطالبة", "متوسط عدد المتابعات"]
    for j, h in enumerate(heads, 2):
        put(14, j, h, bold=True, fill=blue)
    ws.row_dimensions[7].height, ws.row_dimensions[14].height = 30, 44
    for i, x in enumerate(t.itertuples(index=False)):
        r = r0 + i
        put(r, 2, i + 1)
        put(r, 3, safe(x[0]), al=right)
        put(r, 4, int(x[1]), "#,##0")
        put(r, 5, int(x[2]), "#,##0")
        put(r, 6, f"=COUNTIFS({emp},$C{r})", "#,##0")
        put(r, 7, f"=IF(E{r}=0,0,F{r}/E{r})", "0.0%")
        for j in range(8, 12):
            put(r, j, f"=COUNTIFS({emp},$C{r},{typ},{L(j)}$14)", "#,##0")
        put(r, 12, f"=SUMIFS({amt},{emp},$C{r})", "#,##0")
        put(r, 13, f"=IF(F{r}=0,0,L{r}/F{r})", "#,##0")
        put(r, 14, f"=IF(F{r}=0,0,SUMIFS({cnt},{emp},$C{r})/F{r})", "0.0")
    put(T, 2, None, fill=tot)
    put(T, 3, "الإجمالي", bold=True, fill=tot)
    for j in (4, 5, 6, 8, 9, 10, 11, 12):
        put(T, j, f"=SUM({L(j)}{r0}:{L(j)}{r1})", "#,##0", True, tot)
    put(T, 7, f"=IF(E{T}=0,0,F{T}/E{T})", "0.0%", True, tot)
    put(T, 13, f"=IF(F{T}=0,0,L{T}/F{T})", "#,##0", True, tot)
    put(T, 14, f"=IF(F{T}=0,0,SUM({cnt})/F{T})", "0.0", True, tot)
    ws.conditional_formatting.add(f"G{r0}:G{r1}", FormulaRule(formula=[f"G{r0}>$G${T}"], font=Font(color="9C0006", bold=True), fill=PatternFill("solid", bgColor="F8CBAD")))
    band(T + 1, "اللون الأحمر: نسبة الموظف أعلى من متوسط الفريق. «إجمالي حالاته» و«حالاته الإيجابية» من ملف المحفظة. التصنيف آلي من نص آخر إفادة.", 9, None, "595959", 20)
    band(T + 3, "التوصيات")
    for i, x in enumerate(TR_RECS):
        r = T + 4 + i
        put(r, 2, i + 1)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=W)
        put(r, 3, x, al=right)
        ws.row_dimensions[r].height = 30
    for c, v in zip("ABCDEFGHIJKLMN", (2, 6, 30, 14, 14, 14, 14, 13, 13, 13, 14, 14, 13, 13)):
        ws.column_dimensions[c].width = v
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr = __import__("openpyxl").worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.sheet_view.showGridLines = False
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def share_rows(rows, color, first=False, heads=None, of=True):
    """سطر لكل اسم: العدد من الإجمالي، وشريط من 100%، والنسبة"""
    import html as _h
    out = [f'<div class="shr shr-h"><div>{heads[0]}</div><div>{heads[1]}</div><div></div><div class="shr-p">{heads[2]}</div></div>'] if heads else []
    for i, (name, n, tot) in enumerate(rows):
        p = n / tot * 100 if tot else 0
        tail = f" من {int(tot):,}" if of else " حالة"
        out.append(f'<div class="shr{" shr-t" if first and i == 0 else ""}"><div class="shr-n">{_h.escape(str(name))}</div><div class="shr-c"><b>{int(n):,}</b>{tail}</div>'
                   f'<div class="shr-b"><i style="width:{p:.1f}%;background:{color}"></i></div><div class="shr-p">{p:.0f}%</div></div>')
    _html('<div class="shrs">' + "".join(out) + "</div>")


def trust_page():
    inject_css()
    with _ctrl_box():
        c1, c2, c3 = st.columns([2.2, 2.2, 1.2])
        c1.markdown("**1. شيت النشاط كله** (ممكن أكتر من ملف)")
        c2.markdown("**2. ملف المحفظة**")
        fa = c1.file_uploader("شيت النشاط كله (ممكن أكتر من ملف)", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="tr_act")
        fp = c2.file_uploader("ملف المحفظة", type=["xlsx", "xls", "csv"], key="tr_pf")
        if not fa or not fp:
            empty_state("ارفع الملفين", "المحفظة فيها حالة كل عميل، وشيت النشاط فيه آخر إفادة وعدد مرات المتابعة.")
            return
        try:
            act = pd.concat([load_table(f.getvalue(), f.name, ACT_KW)[0] for f in fa], ignore_index=True, sort=False)
        except Exception as e:
            st.error(f"شيت النشاط مش بيتقري: {e}")
            return
        try:
            raw, _s = load_table(fp.getvalue(), fp.name, PORT_KW)
        except Exception as e:
            st.error(f"ملف المحفظة مش بيتقري: {e}")
            return
        m = {k: pick(act, ex, ct, exc) for k, _l, ex, ct, exc in ACT_FIELDS}
        m["collector"] = m["collector"] or pick(act, ["Created by"], ["created by"])
        if not m["collector"] or not m["notes"] or not m["created"]:
            st.error("شيت النشاط لازم يكون فيه المحصل والإفادة (Notes) وتاريخ التسجيل (Created on).")
            return
        n_act = len(act)
        act = act.drop_duplicates()   # نفس الصف مرفوع في ملفين ما يتعدّش مرتين
        w = prepare_activity(act[act[m["collector"]].map(valid_collector)], m)
        ctx = make_ctx(raw, detect_excluded_values(raw, portfolio_columns(raw)), [], True)
        pf, cols = ctx["df"], ctx["cols"]
        if not cols["sub"] or not cols["sales"]:
            st.error("ملف المحفظة لازم يكون فيه الحالة الفرعية (Sub State) والمحصل (Sales Person).")
            return
        key = match_key(pf, w) if len(pf) and len(w) else None
        if key is None or key[3] == 0:
            st.error("مفيش رقم مشترك بين الملفين. لازم رقم الحساب أو رقم المطالبة أو المدين يكون في الاتنين بنفس الشكل.")
            return
        sub = pf[cols["sub"]].fillna("").astype(str).str.strip()
        pc = positive_column(pf)
        states = [s for s in sub.value_counts().index if s]
        c3.markdown("**3. الإعدادات** (اختياري)")
        with _pop(c3, "إعدادات التقرير"):
            use_pc = bool(pc) and st.checkbox(f"الإيجابي من عمود ({pc})", value=True, key="tr_usepc")
            sel_s = [] if use_pc else st.multiselect("الحالات اللي تعتبر إيجابية", states, default=positive_default(states), key="tr_states")
            title = st.text_input("عنوان التقرير", "تقرير الحالات «الإيجابية» التي لم يتم التوصل فيها للعميل", key="tr_title")
            to = st.text_input("إلى (اختياري)", "", key="tr_to")
        pos = pf[pc].fillna("").astype(str).map(norm_ar).isin(["ايجابي", "ايجابيه", "positive"]) if use_pc else sub.isin(sel_s)
        out = ctx["n_raw"] - len(pf)
        chips([(f"حالات المحفظة: {len(pf):,}", ""), (f"الإيجابية: {int(pos.sum()):,}", "good"), (f"المتابعات: {len(act):,}", "")] + ([(f"مستبعد من المحفظة: {out:,}", "warn")] if out else []))
    if not pos.any():
        st.info("مفيش حالات إيجابية. اختار الحالات من (إعدادات التقرير).")
        return
    r = last_note_rows(pf, cols, w, key, pos)
    t = last_note_table(r, pf[cols["sales"]].map(short_name).value_counts())
    b = r[r["تصنيف الإفادة"].isin(LN_BAD)].reset_index(drop=True)
    if len(act) < n_act:
        st.caption(f"{n_act - len(act):,} صف مكرر في شيت النشاط تم احتسابه مرة واحدة.")
    none, ask = r[r["تصنيف الإفادة"] == "مفيش متابعات"], r[r["تصنيف الإفادة"] == LN_ASK]
    if len(none) > 0.3 * len(r):
        st.warning(f"{len(none):,} حالة إيجابية من أصل {len(r):,} ليس لها أي متابعة في الشيت. غالبًا شيت النشاط غير كامل، ارفع فترة أطول.")
    if b.empty:
        st.success("لا توجد حالات إيجابية آخر إفادة فيها تدل على عدم التوصل للعميل.")
    team = len(b) / len(r) * 100
    if len(b):
        import html as _h
        bb = b[b["تصنيف الإفادة"] == LN_NOANS] if (b["تصنيف الإفادة"] == LN_NOANS).any() else b
        ex_s, ex_n = bb["الحالة"].mode().iloc[0], str(bb["آخر إفادة"].mode().iloc[0]).strip() or "فارغة"
        _html(f'<div class="trh"><b>{len(b):,} حالة مسجّلة «إيجابية» في المحفظة، لكن آخر إفادة لا تثبت التوصل للعميل</b>'
              f'<span>مثال: الحالة في المحفظة «{_h.escape(ex_s)}»، وآخر إفادة كتبها المحصل «{_h.escape(ex_n[:60])}».</span></div>')
    kpi_row([
        dict(label="لم يتم التوصل للعميل", value=f"{len(b):,}", bar=team, sub=f"<b>{team:.1f}%</b> من <b>{len(r):,}</b> حالة إيجابية", color=BAD),
        dict(label="مبلغ هذه الحالات", value=f"{b['المبلغ'].sum():,.0f}"),
        dict(label="متوسط المتابعات لكل عميل", value=f"{b['عدد المتابعات'].mean() if len(b) else 0:.1f}", sub=f"<b>{int((b['عدد المتابعات'] < 3).sum()):,}</b> حالة تمت متابعتها مرة أو مرتين فقط"),
    ])
    if len(b):
        with card("نتيجة كل محصل"):
            d = t.sort_values("النسبة %", ascending=False)
            x = d.iloc[0]
            st.caption(f"طريقة القراءة: {x['الموظف']} لديه {x['حالاته الإيجابية']:,} حالة إيجابية، منها {x[TR_MAIN]:,} حالة لم يتم التوصل فيها للعميل، أي {x['النسبة %']:.0f}%.")
            share_rows([("الفريق بالكامل", len(b), len(r))] + list(zip(d["الموظف"], d[TR_MAIN], d["حالاته الإيجابية"])), BAD, first=True, heads=("المحصل", "لم يتم التوصل للعميل", "النسبة"))
        with card(f"سبب عدم التوصل للعميل ({len(b):,} حالة)"):
            vc = b["تصنيف الإفادة"].value_counts().reindex(LN_BAD, fill_value=0)
            share_rows([(x.replace(" / ", " أو "), v, len(b)) for x, v in vc.items()], SECONDARY, heads=("آخر إفادة", "عدد الحالات", "النسبة"), of=False)
    sec("تفاصيل المحصلين", "مرتبة حسب عدد الحالات")
    tv = t[["الموظف", "إجمالي حالاته", "حالاته الإيجابية", TR_MAIN, "النسبة %", "متوسط عدد المتابعات", *LN_BAD, "المبلغ", "آخر إفادة من موظف آخر"]].round({"النسبة %": 1, "المبلغ": 0, "متوسط عدد المتابعات": 1})
    df_view(tv, height=min(560, 60 + 36 * len(tv)), progress_cols={"النسبة %": 100})
    sec("قائمة الحالات", "لكل حالة: المسجّل في المحفظة، وآخر إفادة، وعدد مرات المتابعة")
    c1, c2, c3 = st.columns(3)
    fc = c1.multiselect("المحصل", t["الموظف"].tolist(), key="tr_fc", placeholder="كل المحصلين")
    ft = c2.multiselect("نوع آخر إفادة", LN_BAD, key="tr_ft", placeholder="كل الأنواع")
    fn = c3.selectbox("عدد المتابعات", ["الكل", "مرة واحدة", "أقل من 3", "من 3 إلى 10", "أكثر من 10"], key="tr_fn")
    q, nn = b, b["عدد المتابعات"]
    q = q[{"الكل": nn > 0, "مرة واحدة": nn == 1, "أقل من 3": nn < 3, "من 3 إلى 10": nn.between(3, 10), "أكثر من 10": nn > 10}[fn]]
    if fc:
        q = q[q["الموظف الحالي"].isin(fc)]
    if ft:
        q = q[q["تصنيف الإفادة"].isin(ft)]
    front = ["الموظف الحالي", key[0], "الحالة", "آخر إفادة", "عدد المتابعات", "تصنيف الإفادة", "آخر متابعة", "كاتب آخر إفادة"]
    q = q[front + [c for c in q.columns if c not in front]].sort_values(["الموظف الحالي", "عدد المتابعات"], ascending=[True, False]).reset_index(drop=True)
    st.caption(f"{len(q):,} حالة")
    df_view(q, height=460)
    day = datetime.today()
    if len(b):
        st.download_button("تحميل التقرير Excel", last_note_excel(t, b, title, to.strip(), day), f"تقرير_الحالات_الإيجابية_{day:%d-%m-%Y}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="tr_dl", type="primary", **_DL, **_W)
    if len(ask):
        with st.expander(f"إفادات تحتاج مراجعة يدوية ({len(ask):,}): نصها غير واضح، ولم تُحتسب ضمن «لم يتم التوصل للعميل»"):
            df_view(ask[front].reset_index(drop=True), height=340)
    if len(none):
        with st.expander(f"حالات إيجابية ليس لها أي متابعة في شيت النشاط ({len(none):,})، ولم تُحتسب ضمن «لم يتم التوصل للعميل»"):
            df_view(none[["الموظف الحالي", key[0], "الحالة", "المبلغ"]].reset_index(drop=True), height=340)
    with st.expander("طريقة الحساب"):
        notes_list([
            "<b>الحالة الإيجابية:</b> حالة مسجّلة في المحفظة على أن العميل تم التواصل معه، مثل «تم إبلاغ العميل» أو وعد سداد أو رفض.",
            "<b>آخر إفادة:</b> أحدث ملاحظة مسجّلة على العميل في شيت النشاط. لا يُنظر لما قبلها.",
            "<b>لم يتم التوصل للعميل:</b> آخر إفادة هي لا يرد، أو الرقم مغلق، أو رقم خاطئ، أو إفادة فارغة أو غير مفهومة.",
            "<b>عدد المتابعات:</b> كل الإفادات المسجّلة على العميل، من جميع المحصلين.",
            "<b>آخر إفادة من موظف آخر:</b> حالات كتب آخر إفادة فيها موظف غير المحصل الحالي، فراجعها قبل محاسبته عليها.",
            "ارتفاع النسبة لا يعني أن الإفادة غير صحيحة، فقد يكون العميل رد سابقًا ولم يرد في آخر محاولة.",
        ])


# ===================== اختيار المرحلة =====================
# ===================== الشاشة الرئيسية + التنقل =====================
PAGES_DASH = [
    ("🗂️ داشبورد المحفظة", "🗂️", "داشبورد المحفظة",
     "الإهمال وأخطاء الحالات والوعود لكل محصل في شاشة واحدة، مع شيت Excel كامل.", "ملف المحفظة"),
    ("📊 داشبورد النشاط", "📊", "داشبورد النشاط",
     "المكالمات وأكتر الحالات تكرارًا وأداء المحصلين، ومعاها إجراءات مقترحة.", "شيت النشاط"),
    ("💵 داشبورد السدادات", "💵", "داشبورد السدادات",
     "التحصيل لكل محصل ويوم بيوم، وأكبر السدادات والمدينين المتكررين.", "شيت السدادات"),
    ("🔎 مصداقية الإفادات", "🔎", "مصداقية الإفادات",
     "حالات مسجّلة إيجابية لكن آخر إفادة لا تثبت التوصل للعميل.", "النشاط + المحفظة"),
]
PAGES_TOOLS = [
    ("① معالجة الشيت", "①", "معالجة الشيت", "بيصنّف الشيت الخام ويحسب مدة المكالمة ويميّز الدبليكات."),
    ("② لوحة التحليل", "②", "لوحة التحليل", "لوحة تحليل جاهزة للسكرين شوت من شيت النشاط بعد المراجعة."),
    ("③ دمج الشيتات + Pivot", "③", "دمج الشيتات + Pivot", "دمج أي عدد من شيتات النشاط في شيت واحد مع Pivot Table."),
    ("④ الوعود", "④", "الوعود", "الوعود القائمة والمكسورة من ملف المحفظة."),
    ("⑤ الإهمال", "⑤", "الإهمال", "الحالات اللي محدش تابعها، ومتابعة اللي اتغطى منها."),
    ("⑥ الجدولة المتعثرة", "⑥", "الجدولة المتعثرة", "منتظمة لحد 60 يوم من آخر سداد، وبعدها متعثرة."),
    ("⑦ أخطاء الحالات", "⑦", "أخطاء الحالات", "حالات متعارضة مع السداد أو المبلغ المتبقي."),
    ("⑧ التوزيع", "⑧", "التوزيع", "عدد الحالات والمديونية عند كل محصل."),
    ("⑨ تنظيف أرقام الهواتف", "⑨", "تنظيف أرقام الهواتف", "يظبط عمود الأرقام لصيغة 5xxxxxxxx ويشيل الصفوف اللي رقمها غلط أو فاضي."),
    ("⑩ ظبط شيت الإسناد", "⑩", "ظبط شيت الإسناد", "يوحّد نوع المطالبة ويظبط الهويات والجوالات ورقم الحادث، ويجهّز الملف للرفع."),
]
ALL_PAGES = [p[0] for p in PAGES_DASH + PAGES_TOOLS]


def _go(page):
    st.session_state["page"] = page


def _jump():
    st.session_state["page"] = st.session_state.get("nav_jump") or "home"


def _label(key):
    """اسم الصفحة للعرض من غير الإيموجي والأرقام (المفتاح نفسه زي ما هو)"""
    if key == "home":
        return "الرئيسية"
    return re.sub(r"^[\W\d①-⑳]+", "", key).strip()


# وصف كل صفحة تحت عنوانها
PAGE_HELP = {
    "داشبورد المحفظة": "الإهمال وأخطاء الحالات والوعود لكل محصل، من ملف المحفظة.",
    "داشبورد النشاط": "تقرير المكالمات والحالات وأداء المحصلين وسرعة التسجيل، من شيت النشاط.",
    "مصداقية الإفادات": "مقارنة حالة العميل في المحفظة بآخر إفادة مسجّلة عليه، مع عدد مرات المتابعة.",
    "داشبورد السدادات": "إجمالي التحصيل لكل محصل، وتحقيق التارجت، ومعدل النمو، وأكبر السدادات.",
    "①": "ارفع الشيت الخام، وهيطلع لك مصنّف ومعاه الوقت ومدة المكالمة والدبليكات مميزة بالأصفر.",
    "②": "ارفع الشيت بعد ما تراجعه وتظبطه، وهتطلع لك لوحة تحليل جاهزة للسكرين شوت.",
    "③": "ارفع أي عدد من شيتات النشاط بعد التصنيف، وهتتدمج في شيت واحد مع Pivot Table.",
    "④": "الوعود القائمة والمكسورة من ملف المحفظة (Sub State = واعد بالسداد + تاريخ المتابعة).",
    "⑤": "استخرج تقرير الإهمال لأول مرة، أو تابع تقرير قديم على محفظة حديثة.",
    "⑥": "حالات الجدولة حسب آخر سداد: منتظمة لحد 60 يوم، ومتعثرة بعد كده.",
    "⑦": "الحالات اللي Sub State فيها بيتعارض مع Payment أو Net Amount، ومتابعة اللي اتصلّح منها.",
    "⑧": "عدد الحالات والمديونية لكل محصل، مقسمة على الحالات الفرعية.",
    "⑨": "ارفع أي ملف Excel فيه عمود أرقام، وهيطلع لك نفس الملف بالأرقام الصحيحة بس.",
    "⑩": "ارفع شيت الإسناد زي ما وصلك، وهيطلع لك الملف مظبوط ومعاه تقرير بكل اللي اتعدّل أو اتستبعد.",
}


def page_head(mode, today=True):
    help_ = next((v for k, v in PAGE_HELP.items() if mode.startswith(k) or mode.endswith(k)), "")
    _html(f'<div class="pg"><div><div class="pg-t">{_label(mode)}</div><div class="pg-d">{help_}</div></div>{_today_txt() if today else ""}</div>')


def _preview(i):
    a, b, m = SECONDARY, SKY, _rgba(ACCENT, .45)
    if i == 0:   # صفوف محصلين مقسمة بنوع الملاحظة
        rows = [(150, 46, 22), (118, 40, 16), (92, 30, 12), (60, 22, 9)]
        g = "".join(
            f'<rect x="{252 - 0}" y="{10 + 26 * k}" width="42" height="7" rx="3" fill="{m}"/>'
            f'<rect x="{240 - p}" y="{6 + 26 * k}" width="{p}" height="15" rx="2" fill="{a}"/>'
            f'<rect x="{240 - p - q}" y="{6 + 26 * k}" width="{q - 2}" height="15" rx="2" fill="{WARN}"/>'
            f'<rect x="{240 - p - q - r}" y="{6 + 26 * k}" width="{r - 2}" height="15" rx="2" fill="{BAD}"/>'
            for k, (p, q, r) in enumerate(rows))
    elif i == 1:   # مكالمات: الناجح من الإجمالي
        hs = [(58, 30), (74, 40), (66, 38), (90, 52), (70, 34), (82, 50), (96, 60), (62, 36)]
        g = "".join(
            f'<rect x="{10 + 36 * k}" y="{104 - t}" width="24" height="{t}" rx="3" fill="{b}"/>'
            f'<rect x="{10 + 36 * k}" y="{104 - o}" width="24" height="{o}" rx="3" fill="{a}"/>' for k, (t, o) in enumerate(hs))
    elif i == 3:   # إفادات: المطابق وغير المطابق
        g = "".join(
            f'<rect x="{262 - v}" y="{9 + 25 * k}" width="{v}" height="9" rx="4" fill="{m}"/>'
            f'<circle cx="{282}" cy="{13 + 25 * k}" r="8" fill="{a if o else BAD}"/>'
            f'<path d="{f"M278 {13 + 25 * k}l3 3 5-6" if o else f"M279 {10 + 25 * k}l6 6m0-6l-6 6"}" stroke="{ON}" stroke-width="1.8" fill="none" stroke-linecap="round"/>'
            for k, (v, o) in enumerate(((170, 1), (130, 0), (190, 1), (110, 0))))
    else:   # سدادات: خط تحصيل
        ys = [84, 70, 76, 52, 60, 38, 44, 18]
        pts = " ".join(f"{8 + 41 * k},{y}" for k, y in enumerate(ys))
        g = (f'<path d="M8 104H296M8 72H296M8 40H296" stroke="{LINE}" stroke-width="1.5"/>'
             f'<polygon points="8,104 {pts} 295,104" fill="{GOOD}" opacity="0.14"/>'
             f'<polyline points="{pts}" fill="none" stroke="{GOOD}" stroke-width="3.5" stroke-linejoin="round" stroke-linecap="round"/>'
             f'<circle cx="295" cy="18" r="6" fill="{GOOD}"/>')
    return f'<svg viewBox="0 0 304 110">{g}</svg>'


def _today_txt():
    d = datetime.today()
    return f'<div class="pg-x">{_DAYS_AR[d.weekday()]}، {_ltr(d.strftime("%Y-%m-%d"))}</div>'


def _home_group(title, sub, key, pages, start):
    _html(f'<div class="home-g"><b>{title}</b><span>{sub}</span></div>')
    with _box(key):
        for col, (j, (page, _num, name, desc)) in zip(st.columns(len(pages)), enumerate(pages, start=start)):
            with col, _box(f"hcard_t{j}"):
                _html(f'<div class="ht-t"><i>{_kpi_icon("", _TOOL_SVG[j])}</i>{name}</div><div class="ht-d">{desc}</div>')
                st.button("فتح", key=f"open_t{j}", on_click=_go, args=(page,))


def _theme_lab(name):
    a, b = name.split(" — ")
    return f"{a} {b}" if a == "ليلي" else a


def _set_theme(name):
    st.session_state["ui_theme"] = name


def render_themes():
    """شريط اختيار الشكل: اسم الشكل الحالي ودايرة لكل شكل (الكمبيوتر والموبايل)"""
    dots = []
    for k, t in enumerate(THEMES.values()):
        a, b = (t["card"], t["secondary"]) if t.get("dark") else (t.get("side", t["primary"]), t["secondary"])
        dots.append(f'.st-key-thm_b{k} button{{background:linear-gradient(135deg,{a} 50%,{b} 50%)!important}}')
    cur = list(THEMES).index(_THEME_NAME)
    dots.append(f'.st-key-thm_b{cur} button{{box-shadow:0 0 0 3px var(--card),0 0 0 5px var(--secondary)!important}}')
    with _box("thm_bar"):
        _html(f'<style>{"".join(dots)}</style>')
        _html(f'<div class="thm-l">شكل الواجهة <b>{_theme_lab(_THEME_NAME)}</b></div>')
        for k, name in enumerate(THEMES):
            st.button(_theme_lab(name), key=f"thm_b{k}", on_click=_set_theme, args=(name,), help=_theme_lab(name))


def render_home():
    _html(f'<div class="hero">{_mark("hero-m")}<div class="hero-t">معاك أنهي ملف النهارده؟</div>'
          '<div class="hero-d">ارفع الملف في القسم بتاعه، والنتيجة بتطلع جاهزة للمتابعة أو الإرسال.</div>'
          f'<div class="hero-x">{_today_txt()}</div></div>')
    with _box("home_dash"):
        for col, (i, (key, _icon, title, desc, needs)) in zip(st.columns(4), enumerate(PAGES_DASH)):
            with col, _box(f"hcard_d{i}"):
                _html(f'<div class="hd-p">{_preview(i)}</div><div class="hd-t">{title}</div><div class="hd-d">{desc}</div>'
                      f'<div class="hd-n">الملف المطلوب: <b>{needs}</b></div>')
                st.button("افتح الداشبورد", key=f"open_d{i}", on_click=_go, args=(key,), type="primary", **_W)
    _home_group("أدوات شيت النشاط", "بالترتيب: عالج الشيت، راجعه، وبعدين حلّله أو ادمجه", "home_tools_act", PAGES_TOOLS[:3], 0)
    _home_group("أدوات ملف المحفظة", "كل أداة بتطلع شيت Excel لوحدها", "home_tools_pf", PAGES_TOOLS[3:8], 3)
    _home_group("تجهيز الملفات", "قبل الرفع على النظام أو الاتصال", "home_tools_gen", PAGES_TOOLS[8:], 8)
    render_themes()


_TOOL_SVG = ["wand", "rate", "merge", "cal", "clock", "doc", "alert", "split", "mobile", "list"]
_NAV_ICONS = {"معالجة الشيت": "auto_fix_high", "لوحة التحليل": "monitoring", "دمج الشيتات + Pivot": "merge", "الوعود": "event_available",
              "الإهمال": "schedule", "الجدولة المتعثرة": "calendar_month", "أخطاء الحالات": "rule", "التوزيع": "groups",
              "تنظيف أرقام الهواتف": "phone_iphone", "ظبط شيت الإسناد": "assignment", "home": "home", "داشبورد المحفظة": "folder_open", "داشبورد النشاط": "call", "مصداقية الإفادات": "fact_check", "داشبورد السدادات": "payments"}


def render_sidebar(mode):
    """القائمة الجانبية (الكمبيوتر). على الموبايل بيظهر الشريط العلوي بدالها"""
    def item(page, k):
        lab = _label(page)
        ic = _NAV_ICONS.get(page) or _NAV_ICONS.get(lab)
        kw = {"icon": f":material/{ic}:"} if ic and _ver() >= (1, 39) else {}
        st.button(lab, key=f"nav_{k}", on_click=_go, args=(page,), type="primary" if page == mode else "secondary", **kw, **_W)

    with st.sidebar:
        _html(f'<div class="sb-brand">{_mark("sb-m")}'
              '<div><div class="sb-t">متابعة التحصيل</div><div class="sb-s">إجادة لتحصيل الديون</div></div></div>')
        item("home", "home")
        _html('<div class="sb-g">الداشبوردات</div>')
        for i, p in enumerate(PAGES_DASH):
            item(p[0], f"d{i}")
        _html('<div class="sb-g">أدوات شيت النشاط</div>')
        for i, p in enumerate(PAGES_TOOLS[:3]):
            item(p[0], f"t{i}")
        _html('<div class="sb-g">أدوات ملف المحفظة</div>')
        for i, p in enumerate(PAGES_TOOLS[3:8], start=3):
            item(p[0], f"t{i}")
        _html('<div class="sb-g">تجهيز الملفات</div>')
        for i, p in enumerate(PAGES_TOOLS[8:], start=8):
            item(p[0], f"t{i}")
        st.selectbox("شكل الواجهة", list(THEMES), key="ui_theme", format_func=_theme_lab)


def render_top_bar(mode):
    """شريط الموبايل"""
    with _box("topbar"):
        c1, c2 = _cols([2, 1.4])
        c1.markdown(
            f'<div class="brand">{_mark("sb-m")}'
            '<div><div class="brand-t">متابعة التحصيل</div><div class="brand-s">إجادة لتحصيل الديون</div></div></div>',
            unsafe_allow_html=True)
        st.session_state["nav_jump"] = mode
        c2.selectbox("انتقل إلى", ["home"] + ALL_PAGES, key="nav_jump", format_func=_label,
                     label_visibility="collapsed", on_change=_jump)


mode = st.session_state.get("page", "home")
if mode != "home" and mode not in ALL_PAGES:
    mode = "home"
render_sidebar(mode)
render_top_bar(mode)
if mode == "home":
    render_home()
    st.stop()
if mode in [p[0] for p in PAGES_TOOLS[:8]]:
    _h1, _h2 = _cols([4, 1.15])
    with _h1:
        page_head(mode, today=False)
    with _h2:
        global_exclusion_ui()
    _CARD_N[0] = 0
else:   # الداشبوردات ليها إعداداتها، وتجهيز الملفات بيشتغل على كل الصفوف من غير استبعاد
    page_head(mode)
    _CARD_N[0] = 0

# ============================================================
# داشبورد المحفظة / داشبورد النشاط
# ============================================================
if mode.endswith("داشبورد المحفظة"):
    portfolio_page()

elif mode.endswith("داشبورد النشاط"):
    activity_page()

elif mode.endswith("داشبورد السدادات"):
    payments_page()

elif mode.endswith("مصداقية الإفادات"):
    trust_page()

# ============================================================
# المرحلة 1: التصنيف
# ============================================================
elif mode.startswith("①"):

    try:
        model, vectorizer = load_models()
    except Exception as e:
        st.error(f"تعذر تحميل الموديل: {e}")
        st.info("تأكد من وجود: model.pkl و vectorizer.pkl في نفس المجلد")
        st.stop()

    uploaded_file = st.file_uploader(
        "ارفع ملف Excel الخام",
        type=["xlsx", "xls"],
        key="classify_upload"
    )

    if uploaded_file is not None:
        df_raw = pd.read_excel(uploaded_file)
        df_raw.columns = df_raw.columns.str.strip()
        df_raw = apply_global_exclusion(df_raw)
        original_count = len(df_raw)
        st.success(f"تم استلام الملف — {original_count:,} صف")

        all_cols = ["— لا يوجد —"] + list(df_raw.columns)

        def get_default_index(candidates, keywords=None):
            found = find_column(df_raw, candidates, keywords)
            if found and found in all_cols:
                return all_cols.index(found)
            return 0

        _map = st.expander("الأعمدة المكتشفة (راجعها قبل التشغيل)", expanded=True)
        c1, c2 = _map.columns(2)
        with c1:
            notes_col = st.selectbox("عمود الإفادة / Notes *مطلوب*", all_cols,
                index=get_default_index(["Notes", "NOTES", "ملاحظات", "الملاحظات", "الإفادة"]))
            created_col = st.selectbox("عمود التاريخ (CREATED ON)", all_cols,
                index=get_default_index(["CREATED ON", "Created On", "Created"], ["CREATED", "تاريخ"]))
            collector_col = st.selectbox("عمود اسم المحصل", all_cols,
                index=get_default_index(["اسم المحصل", "المحصل", "Collector", "Agent"], ["محصل", "collector", "agent"]))
        with c2:
            account_col = st.selectbox("عمود رقم الأكونت / Account", all_cols,
                index=get_default_index(["رقم الاكونت", "Account", "ACCOUNT"], ["ACCOUNT", "اكونت", "حساب"]))
            claims_col = st.selectbox("عمود CLAIMS", all_cols,
                index=get_default_index(["CLAIMS", "Claims", "Claim"], ["CLAIM"]))
            debitor_col = st.selectbox("عمود DEBITOR / المدين", all_cols,
                index=get_default_index(["DEBITOR", "Debitor", "Debtor", "المدين"], ["DEBITOR", "DEBTOR", "مدين"]))

        def clean_sel(v):
            return None if v == "— لا يوجد —" else v

        notes_col = clean_sel(notes_col)
        created_col = clean_sel(created_col)
        collector_col = clean_sel(collector_col)
        account_col = clean_sel(account_col)
        claims_col = clean_sel(claims_col)
        debitor_col = clean_sel(debitor_col)

        if not notes_col:
            st.error("يجب اختيار عمود الإفادة (Notes)")
            st.stop()

        if st.button("تشغيل التصنيف", type="primary", **_W):
            df = df_raw.copy()

            with st.spinner("جاري التصنيف..."):
                df[notes_col] = df[notes_col].apply(clean_text)
                X = vectorizer.transform(df[notes_col])
                df["ناجحه"] = model.predict(X)
                empty_mask = df[notes_col].isna() | (df[notes_col].astype(str).str.strip() == "")
                df.loc[empty_mask, "ناجحه"] = 0

            # تمييز الدبليكات بدون حذف
            dup_cols = [c for c in [collector_col, account_col, claims_col, notes_col, debitor_col] if c]
            dup_count = 0
            df["دبليكات"] = ""
            if len(dup_cols) >= 2:
                is_dup = df.duplicated(subset=dup_cols, keep=False)
                df.loc[is_dup, "دبليكات"] = "نعم"
                dup_count = int(is_dup.sum())

            # الوقت + مدة المكالمة
            if created_col:
                df[created_col] = pd.to_datetime(df[created_col], errors="coerce")
                # ناتج Excel بالظبط: MOD(Created_On, 1) = كسر من اليوم (0→1)
                def _excel_mod_time(ts):
                    if pd.isna(ts):
                        return None
                    # نفس حساب MOD في Excel
                    return (
                        ts.hour * 3600
                        + ts.minute * 60
                        + ts.second
                        + ts.microsecond / 1_000_000
                    ) / 86400.0

                df["الوقت"] = df[created_col].apply(_excel_mod_time)
                if collector_col:
                    df = df.sort_values(by=[collector_col, created_col], ascending=[True, True]).reset_index(drop=True)
                    df["مدة المكالمة"] = np.nan
                    for i in range(1, len(df)):
                        same = (
                            pd.notna(df.loc[i, collector_col]) and pd.notna(df.loc[i - 1, collector_col])
                            and str(df.loc[i, collector_col]).strip() == str(df.loc[i - 1, collector_col]).strip()
                        )
                        has_t = pd.notna(df.loc[i, created_col]) and pd.notna(df.loc[i - 1, created_col])
                        if same and has_t:
                            delta = (df.loc[i, created_col] - df.loc[i - 1, created_col]).total_seconds() / 60
                            if 0 < delta <= 180:
                                df.loc[i, "مدة المكالمة"] = round(delta, 2)

            today = datetime.today().strftime("%Y-%m-%d")
            output_name = f"EJADA_classified_{today}.xlsx"
            yellow_fill = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")

            with pd.ExcelWriter(output_name, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="النتائج")
                ws = writer.sheets["النتائج"]
                # فورمات العرض زي Excel: h:mm:ss AM/PM على قيمة MOD الرقمية
                time_col_idx = None
                dup_col_idx = None
                for idx, cell in enumerate(ws[1], start=1):
                    if cell.value == "الوقت":
                        time_col_idx = idx
                    if cell.value == "دبليكات":
                        dup_col_idx = idx
                if time_col_idx is not None:
                    for row in range(2, ws.max_row + 1):
                        cell = ws.cell(row=row, column=time_col_idx)
                        if cell.value is not None and cell.value != "":
                            try:
                                cell.value = float(cell.value)
                            except (TypeError, ValueError):
                                pass
                            cell.number_format = "h:mm:ss AM/PM"
                if dup_col_idx is not None:
                    for row in range(2, ws.max_row + 1):
                        if ws.cell(row=row, column=dup_col_idx).value == "نعم":
                            for col in range(1, ws.max_column + 1):
                                ws.cell(row=row, column=col).fill = yellow_fill

            st.success(
                f"اكتمل التصنيف — **{len(df):,}** إفادة "
                f"| دبليكات مميزة بالأصفر: **{dup_count}** (لم يُحذف شيء)"
            )
            with open(output_name, "rb") as f:
                st.download_button(
                    "تحميل الشيت المصنف",
                    data=f,
                    file_name=output_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    **_DL, **_W
                )
            st.info("بعد ما تراجع الشيت وتمسح الدبليكات اللي عايزها، افتح «لوحة التحليل» وارفع الشيت النهائي للتحليل.")

# ============================================================
# المرحلة 2: التحليل فقط
# ============================================================
elif mode.startswith("②"):

    uploaded_files = st.file_uploader(
        "ارفع شيت واحد أو أكثر (بعد المراجعة) — هيتدمجو مع بعض للتحليل",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        key="analysis_upload"
    )

    if not uploaded_files:
        st.info("ارفع شيت واحد أو أكتر عشان نبني لوحة التحليل على الإجمالي")
        st.stop()

    def _score_sheet(xl, name):
        try:
            tmp = pd.read_excel(xl, sheet_name=name, nrows=30)
            tmp = tmp.dropna(axis=1, how="all")
            cols = [str(c).strip() for c in tmp.columns]
            score = len(cols)
            keywords = ["ناجحه", "ناجح", "notes", "ملاحظات", "محصل", "created", "مدة",
                        "account", "اكونت", "claims", "debitor", "مدين", "دبليك", "الوقت"]
            joined = " ".join(cols).lower()
            for kw in keywords:
                if kw in joined:
                    score += 15
            if len(cols) <= 2:
                score -= 20
            if "count of" in joined or "sum of" in joined or "تقرير" in joined:
                score -= 25
            return score
        except Exception:
            return -999

    def _read_best_table(file_obj, filename):
        """يقرأ أفضل شيت داتا من الملف مع اكتشاف الهيدر"""
        xl = pd.ExcelFile(file_obj)
        scored = sorted(((_score_sheet(xl, n), n) for n in xl.sheet_names), reverse=True)
        chosen_sheet = scored[0][1]
        df_local = None
        header_used = 0
        for hdr in [0, 1, 2, 3, 4, 5]:
            trial = pd.read_excel(xl, sheet_name=chosen_sheet, header=hdr)
            trial = trial.dropna(axis=1, how="all")
            trial.columns = trial.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
            unnamed = [c for c in trial.columns if str(c).startswith("Unnamed")]
            trial2 = trial.drop(columns=unnamed, errors="ignore") if unnamed else trial
            cols = list(trial2.columns)
            if len(cols) < 2:
                continue
            joined = " ".join(cols).lower()
            if len(cols) == 1 and ("تقرير" in cols[0] or "count of" in joined):
                continue
            hits = sum(
                1 for c in cols
                for kw in ["ناجحه", "ناجح", "notes", "محصل", "created", "مدة", "account", "اكونت", "claims", "مدين", "دبليك"]
                if kw in str(c).lower()
            )
            if hits >= 1 or (len(cols) >= 4 and hdr == 0):
                df_local = trial2
                header_used = hdr
                break
            if df_local is None or len(cols) > len(df_local.columns):
                df_local = trial2
                header_used = hdr
        if df_local is None:
            df_local = pd.read_excel(xl, sheet_name=chosen_sheet)
            df_local = df_local.dropna(axis=1, how="all")
            df_local.columns = df_local.columns.astype(str).str.strip()
        df_local["__مصدر_الملف__"] = filename
        return df_local, chosen_sheet, header_used

    frames = []
    read_log = []
    for f in uploaded_files:
        try:
            part, sheet_name, hdr = _read_best_table(f, f.name)
            frames.append(part)
            read_log.append({
                "الملف": f.name,
                "الشيت": sheet_name,
                "صف الهيدر": hdr + 1,
                "الصفوف": len(part),
                "الأعمدة": len([c for c in part.columns if c != "__مصدر_الملف__"])
            })
        except Exception as e:
            st.error(f"تعذر قراءة الملف {f.name}: {e}")

    if not frames:
        st.error("لم يتم قراءة أي ملف بنجاح")
        st.stop()

    df = pd.concat(frames, ignore_index=True, sort=False)
    # توحيد أسماء الأعمدة + دمج أعمدة ناجحه/ناجحة في عمود واحد
    df.columns = df.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    df = unify_result_columns(df)
    df = apply_global_exclusion(df)

    st.success(
        f"تم دمج **{len(uploaded_files)}** ملف — الإجمالي **{len(df):,}** صف | **{len(df.columns)}** عمود"
    )
    with st.expander("تفاصيل الملفات وعينة من البيانات", expanded=False):
        df_show(pd.DataFrame(read_log))
        st.caption("الأعمدة: " + "، ".join(str(c) for c in df.columns if c != "__مصدر_الملف__"))
        df_show(df.head(8))

    cols_join = " ".join(map(str, df.columns)).lower()
    if len([c for c in df.columns if c != "__مصدر_الملف__"]) <= 2 or "count of" in cols_join:
        st.warning(
            "يبدو إن بعض الملفات Pivot / تقرير ملخص مش جدول البيانات. "
            "تأكد إن الملفات فيها أعمدة زي: Notes / ناجحه / اسم المحصل / CREATED ON."
        )

    if len(df.columns) == 0:
        st.error("الملف مفيهوش أعمدة مقروءة. تأكد إن الصف الأول فيه أسماء الأعمدة.")
        st.stop()


    all_cols = ["— لا يوجد —"] + [c for c in df.columns if c != "__مصدر_الملف__"]

    def _default(cands, kws=None):
        found = find_column(df, cands, kws)
        return all_cols.index(found) if found and found in all_cols else 0

    _map = st.expander("الأعمدة المستخدمة في التحليل (عدّلها لو في غلط)", expanded=_default(["ناجحه", "ناجحة", "ناجح", "success", "Success", "result"], ["ناجح", "success"]) == 0)
    a1, a2 = _map.columns(2)
    with a1:
        success_col = st.selectbox(
            "عمود نتيجة التصنيف (ناجحه) *مطلوب*",
            all_cols,
            index=_default(["ناجحه", "ناجحة", "ناجح", "success", "Success", "result"], ["ناجح", "success"])
        )
        collector_col = st.selectbox(
            "عمود اسم المحصل",
            all_cols,
            index=_default(["اسم المحصل", "المحصل", "Collector", "Agent"], ["محصل", "collector", "agent"])
        )
        duration_col = st.selectbox(
            "عمود مدة المكالمة",
            all_cols,
            index=_default(["مدة المكالمة", "المدة", "Duration"], ["مدة", "duration"])
        )
        account_col = st.selectbox(
            "عمود رقم الحساب / Account",
            all_cols,
            index=_default(
                ["Customer Account Number", "رقم الاكونت", "Account", "ACCOUNT", "رقم الحساب"],
                ["ACCOUNT", "اكونت", "حساب", "Customer"]
            )
        )
    with a2:
        created_col = st.selectbox(
            "عمود التاريخ (CREATED ON)",
            all_cols,
            index=_default(["CREATED ON", "Created On", "Created"], ["CREATED", "تاريخ"])
        )
        dup_col = st.selectbox(
            "عمود الدبليكات",
            all_cols,
            index=_default(["دبليكات", "دبليك"], ["دبليك"])
        )
        time_col = st.selectbox(
            "عمود الوقت",
            all_cols,
            index=_default(["الوقت", "وقت"], ["وقت"])
        )
        assign_col = st.selectbox(
            "عمود تاريخ الإسناد (Claim/Assign Date)",
            all_cols,
            index=_default(
                ["Claim/Assign Date", "Claim Assign Date", "تاريخ الإسناد", "Assign Date"],
                ["ASSIGN", "إسناد", "اسناد"]
            )
        )
        incident_col = st.selectbox(
            "عمود تاريخ الحادث (Claim/Debit Date)",
            all_cols,
            index=_default(
                ["Claim/Debit Date", "Claim Debit Date", "تاريخ الحادث", "Debit Date", "Due Date"],
                ["DEBIT", "حادث", "DEBT"]
            )
        )

    def _clean(v):
        return None if v == "— لا يوجد —" else v

    success_col = _clean(success_col)
    collector_col = _clean(collector_col)
    duration_col = _clean(duration_col)
    account_col = _clean(account_col)
    created_col = _clean(created_col)
    dup_col = _clean(dup_col)
    time_col = _clean(time_col)
    assign_col = _clean(assign_col)
    incident_col = _clean(incident_col)

    if success_col is None:
        st.error("لازم تختار عمود نتيجة التصنيف (ناجحه أو ما يعادله)")
        st.stop()

    st.markdown("##### بيانات ظهور التقرير")
    rmeta1, rmeta2, rmeta3, rmeta4 = st.columns([2, 2, 1, 1])
    with rmeta1:
        report_company = st.text_input(
            "اسم الشركة / المحفظة",
            value="",
            placeholder="مثال: اسم الشركة / المحفظة"
        ).strip()
    with rmeta2:
        report_period = st.text_input(
            "اسم الفترة",
            value="الفترة الأولى",
            placeholder="مثال: الفترة الأولى"
        ).strip()
    with rmeta3:
        period_from = st.text_input(
            "من الساعة",
            value="1",
            placeholder="مثال: 1"
        ).strip()
    with rmeta4:
        period_to = st.text_input(
            "إلى الساعة",
            value="4",
            placeholder="مثال: 4"
        ).strip()

    if not run_button("عرض لوحة التحليل", uploaded_files, "run_analysis", **_W):
        st.stop()
    df, _who = collector_filter(df, "flt_analysis", collector_col)

    # تطبيع عمود النجاح (يقبل 0/1 أو نعم/لا أو true/false)
    raw_s = df[success_col]
    if raw_s.dtype == object:
        mapped = raw_s.astype(str).str.strip().str.lower().map({
            "1": 1, "0": 0, "نعم": 1, "لا": 0, "true": 1, "false": 0,
            "ناجحة": 1, "غير ناجحة": 0, "yes": 1, "no": 0
        })
        df[success_col] = pd.to_numeric(mapped, errors="coerce").fillna(
            pd.to_numeric(raw_s, errors="coerce")
        ).fillna(0).astype(int)
    else:
        df[success_col] = pd.to_numeric(raw_s, errors="coerce").fillna(0).astype(int)

    total = len(df)
    success_count = int((df[success_col] == 1).sum())
    fail_count = int((df[success_col] == 0).sum())
    success_rate = (success_count / total * 100) if total else 0
    has_duration = duration_col is not None and df[duration_col].notna().any()
    duration = pd.to_numeric(df[duration_col], errors="coerce").dropna() if has_duration else pd.Series(dtype=float)
    # إجمالي الحسابات = عدد الحسابات الفريدة
    if account_col and account_col in df.columns:
        total_accounts = int(df[account_col].nunique())
    else:
        total_accounts = None
    remaining_dups = 0
    if dup_col and dup_col in df.columns:
        remaining_dups = int((df[dup_col].astype(str).str.strip() == "نعم").sum())

    # ========== عنوان التقرير ==========
    report_date = datetime.today().strftime("%Y-%m-%d")
    # عنوان ديناميكي: نشاط {الفترة} لمحصلين {الشركة}
    company_part = report_company if report_company else "الشركة"
    period_part = report_period if report_period else "الفترة"
    if period_from and period_to:
        period_range = f"من الساعة {period_from} إلى الساعة {period_to}"
        report_title = f"نشاط {period_part} ({period_range}) لمحصلين {company_part}"
        period_display = f"{period_part} — {period_range}"
    else:
        report_title = f"نشاط {period_part} لمحصلين {company_part}"
        period_display = period_part

    _logo_banner(report_title, "، ".join(x for x in ("شركة إجادة لتحصيل الديون", who_txt(_who), _ltr(report_date)) if x), f"{total:,} مكالمة")

    # ========== المؤشرات ==========
    kpi_row([
        dict(label="اجمالي المكالمات", value=f"{total:,}"),
        dict(label="اجمالي الحسابات", value=f"{total_accounts:,}" if total_accounts is not None else "—"),
        dict(label="نسبة نجاح المكالمات", value=f"{success_rate:.2f}%"),
        dict(label="متوسط مدة المكالمة", value=f"{duration.mean():.2f}" if has_duration and len(duration) else "—",
             sub="دقيقة" if has_duration and len(duration) else ""),
    ])

    # ========== تقرير HTML للموبايل / الكمبيوتر (بدون اعتماد على Plotly CDN) ==========
    COLOR_OK, COLOR_BAD, COLOR_MID = SECONDARY, GRAY, PRIMARY

    def _css_bars(items, value_key, label_key, color=PRIMARY, max_v=None):
        """رسم أعمدة CSS بسيطة تشتغل على الآيفون بدون JavaScript"""
        if not items:
            return "<p style='color:#56608A'>لا توجد بيانات</p>"
        vals = [float(x[value_key]) for x in items]
        mx = max(vals) if max_v is None else max_v
        mx = mx if mx > 0 else 1
        rows = []
        for it in items:
            v = float(it[value_key])
            pct = max(2, round(v / mx * 100, 1))
            rows.append(
                f"<div class='bar-row'>"
                f"<div class='bar-label'>{it[label_key]}</div>"
                f"<div class='bar-track'><div class='bar-fill' style='width:{pct}%;background:{color}'></div></div>"
                f"<div class='bar-val'>{int(v) if float(v).is_integer() else round(v,1)}</div>"
                f"</div>"
            )
        return "".join(rows)

    def _donut_legend(parts):
        # parts: list of (label, value, color)
        total_v = sum(p[1] for p in parts) or 1
        lis = []
        for label, val, color in parts:
            pct = round(val / total_v * 100, 1)
            lis.append(
                f"<div class='legend-item'>"
                f"<span class='dot' style='background:{color}'></span>"
                f"<span>{label}</span>"
                f"<strong>{val:,}</strong>"
                f"<span class='pct'>({pct}%)</span>"
                f"</div>"
            )
        return "".join(lis)

    # توزيع النجاح
    success_legend = _donut_legend([
        ("ناجحة", success_count, COLOR_OK),
        ("غير ناجحة", fail_count, COLOR_BAD),
    ])

    # متوسط مدة المكالمة حسب النتيجة
    duration_bars = ""
    duration_bins_legend = ""
    if has_duration and len(duration):
        avg_map = df.groupby(success_col)[duration_col].mean().to_dict()
        dur_items = []
        if 0 in avg_map:
            dur_items.append({"label": "غير ناجحة", "value": round(float(avg_map[0]), 1)})
        if 1 in avg_map:
            dur_items.append({"label": "ناجحة", "value": round(float(avg_map[1]), 1)})
        duration_bars = _css_bars(dur_items, "value", "label", COLOR_OK)

        short = int((duration <= 5).sum())
        mid = int(((duration > 5) & (duration <= 15)).sum())
        long_ = int((duration > 15).sum())
        duration_bins_legend = _donut_legend([
            ("≤ 5 د", short, COLOR_OK),
            ("5–15 د", mid, COLOR_MID),
            ("> 15 د", long_, COLOR_BAD),
        ])

    # المحصلين
    collector_bars = ""
    collector_success_bars = ""
    collector_table_html = ""
    if collector_col and collector_col in df.columns:
        stats_r = (
            df.groupby(collector_col)
            .agg(اجمالي=(success_col, "count"), ناجحة=(success_col, "sum"))
            .reset_index()
        )
        stats_r["نسبة%"] = (stats_r["ناجحة"] / stats_r["اجمالي"] * 100).round(1)
        stats_r = stats_r.sort_values("اجمالي", ascending=False)
        items_all = [{"label": str(r[collector_col]), "value": int(r["اجمالي"])} for _, r in stats_r.iterrows()]
        items_ok = [{"label": str(r[collector_col]), "value": int(r["ناجحة"])} for _, r in stats_r.iterrows()]
        collector_bars = _css_bars(items_all, "value", "label", PRIMARY)
        collector_success_bars = _css_bars(items_ok, "value", "label", COLOR_OK)
        rows = ""
        for _, r in stats_r.iterrows():
            rows += (
                f"<tr><td>{r[collector_col]}</td><td>{int(r['اجمالي'])}</td>"
                f"<td>{int(r['ناجحة'])}</td><td>{r['نسبة%']}%</td></tr>"
            )
        collector_table_html = f"""
        <h3 class="sec-title">أداء المحصلين</h3>
        <div class="table-wrap">
          <table>
            <thead><tr><th>المحصل</th><th>اجمالي المكالمات</th><th>الناجحة</th><th>نسبة النجاح</th></tr></thead>
            <tbody>{rows}</tbody>
          </table>
        </div>
        """

    # سنة الإسناد
    year_bars = ""
    if assign_col and assign_col in df.columns:
        tmp_a = df.copy()
        tmp_a[assign_col] = pd.to_datetime(tmp_a[assign_col], errors="coerce")
        tmp_a = tmp_a.dropna(subset=[assign_col])
        tmp_a = tmp_a[tmp_a[success_col] == 1]
        if len(tmp_a):
            tmp_a["سنة"] = tmp_a[assign_col].dt.year.astype(int)
            by_year = tmp_a.groupby("سنة").size().reset_index(name="عدد").sort_values("سنة")
            year_items = [{"label": str(int(r["سنة"])), "value": int(r["عدد"])} for _, r in by_year.iterrows()]
            year_bars = _css_bars(year_items, "value", "label", PRIMARY)

    # سنة الحادث
    incident_bars = ""
    if incident_col and incident_col in df.columns:
        tmp_i = df.copy()
        tmp_i[incident_col] = pd.to_datetime(tmp_i[incident_col], errors="coerce")
        tmp_i = tmp_i.dropna(subset=[incident_col])
        tmp_i = tmp_i[tmp_i[success_col] == 1]
        if len(tmp_i):
            tmp_i["سنة_الحادث"] = tmp_i[incident_col].dt.year.astype(int)
            by_inc = tmp_i.groupby("سنة_الحادث").size().reset_index(name="عدد").sort_values("سنة_الحادث")
            inc_items = [{"label": str(int(r["سنة_الحادث"])), "value": int(r["عدد"])} for _, r in by_inc.iterrows()]
            incident_bars = _css_bars(inc_items, "value", "label", COLOR_OK)

    avg_dur_txt = f"{duration.mean():.2f}" if has_duration and len(duration) else "—"
    accounts_txt = f"{total_accounts:,}" if total_accounts is not None else "—"
    logo_img = (
        f'<img class="logo" src="data:image/png;base64,{EJADA_LOGO_B64}" '
        f'alt="إجادة" />'
    )

    year_section = ""
    if year_bars:
        year_section = f"""
        <div class="card-block">
          <h3 class="sec-title">عدد المكالمات الناجحة من سنة الإسناد</h3>
          {year_bars}
        </div>
        """
    incident_section = ""
    if incident_bars:
        incident_section = f"""
        <div class="card-block">
          <h3 class="sec-title">عدد المكالمات الناجحة من سنين الحادث</h3>
          {incident_bars}
        </div>
        """

    duration_section = ""
    if duration_bars or duration_bins_legend:
        duration_section = f"""
        <div class="card-block">
          <h3 class="sec-title">متوسط مدة المكالمة حسب النتيجة</h3>
          {duration_bars}
        </div>
        <div class="card-block">
          <h3 class="sec-title">توزيع مدد المكالمات</h3>
          <div class="legend">{duration_bins_legend}</div>
        </div>
        """

    collector_section = ""
    if collector_bars:
        collector_section = f"""
        <div class="card-block">
          <h3 class="sec-title">اجمالي المكالمات لكل محصل</h3>
          {collector_bars}
        </div>
        <div class="card-block">
          <h3 class="sec-title">عدد المكالمات الناجحة لكل محصل</h3>
          {collector_success_bars}
        </div>
        """

    html_report = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover" />
<meta name="apple-mobile-web-app-capable" content="yes" />
<title>{report_title} — إجادة</title>
<style>
  * {{ box-sizing: border-box; -webkit-tap-highlight-color: transparent; }}
  html, body {{
    margin: 0; padding: 0; background: #F4F6FB; color: #101B3B;
    font-family: "IBM Plex Sans Arabic", -apple-system, BlinkMacSystemFont, "Segoe UI", Tahoma, Arial, sans-serif;
    -webkit-text-size-adjust: 100%;
  }}
  .page {{ width: 100%; max-width: 980px; margin: 0 auto; padding: 12px; }}
  .header {{
    background: #0B2A6B;
    color: #fff; border-radius: 10px; padding: 14px 16px;
    display: flex; align-items: center; gap: 12px; margin-bottom: 12px;
  }}
  .logo {{
    width: 56px; height: 56px; object-fit: contain;
    background: #fff; border-radius: 10px; padding: 6px; flex-shrink: 0;
  }}
  .header h1 {{ margin: 0; font-size: 1.1rem; }}
  .header p {{ margin: 4px 0 0; opacity: .92; font-size: .82rem; }}
  .cards {{
    display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-bottom: 12px;
  }}
  .card {{
    background: #fff; border-radius: 10px; padding: 14px 16px;
    border: 1px solid #D9DFEC;
  }}
  .card .label {{ color: #56608A; font-size: .75rem; margin-bottom: 4px; }}
  .card .value {{ font-size: 1.15rem; font-weight: 700; color: #0B2A6B; }}
  .card-block {{
    background: #fff; border-radius: 10px; padding: 14px 16px;
    border: 1px solid #D9DFEC; margin-bottom: 12px;
  }}
  .sec-title {{ margin: 0 0 10px; color: #0B2A6B; font-size: 1rem; }}
  .bar-row {{
    display: grid; grid-template-columns: 34% 1fr 48px;
    gap: 6px; align-items: center; margin-bottom: 8px;
  }}
  .bar-label {{ font-size: .78rem; color: #101B3B; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .bar-track {{ background: #E6EAF4; border-radius: 3px; height: 14px; overflow: hidden; }}
  .bar-fill {{ height: 100%; border-radius: 3px; }}
  .bar-val {{ font-size: .78rem; font-weight: 700; color: #0B2A6B; text-align: left; }}
  .legend {{ display: flex; flex-direction: column; gap: 8px; }}
  .legend-item {{
    display: grid; grid-template-columns: 12px 1fr auto auto;
    gap: 8px; align-items: center; font-size: .88rem;
  }}
  .dot {{ width: 12px; height: 12px; border-radius: 50%; display: inline-block; }}
  .pct {{ color: #56608A; }}
  .table-wrap {{ width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; }}
  table {{ width: 100%; min-width: 420px; border-collapse: collapse; font-size: .86rem; background: #fff; }}
  th, td {{ padding: 10px 8px; border-bottom: 1px solid #E6EAF4; text-align: right; }}
  th {{ background: #0B2A6B; color: #fff; }}
  .footer {{ text-align: center; color: #56608A; font-size: .75rem; margin: 16px 0; }}
  .hint {{
    background: #E6EAF4; color: #101B3B; border-radius: 10px;
    padding: 10px 12px; font-size: .8rem; margin-bottom: 12px; line-height: 1.5;
  }}
  @media (min-width: 700px) {{
    .page {{ padding: 20px; }}
    .cards {{ grid-template-columns: repeat(4, 1fr); gap: 12px; }}
    .card .value {{ font-size: 1.35rem; }}
    .header h1 {{ font-size: 1.35rem; }}
    .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }}
  }}
  @media (min-width: 1024px) {{
    .page {{ padding: 24px; }}
    .card .value {{ font-size: 1.45rem; }}
  }}
</style>
</head>
<body>
  <div class="page">
    <div class="header">
      {logo_img}
      <div>
        <h1>{report_title}</h1>
        <p>شركة إجادة لتحصيل الديون | {report_date}{" | " + who_txt(_who) if _who else ""}</p>
        <p style="margin:2px 0 0;opacity:.9;font-size:.8rem;">{company_part} — {period_display}</p>
      </div>
    </div>

    <div class="hint">
      على الآيفون: إذا وصل الملف على واتساب اضغط عليه → شارك → حفظ في Files ثم افتحه من تطبيق Files بـ Safari.
    </div>

    <div class="cards">
      <div class="card"><div class="label">اجمالي المكالمات</div><div class="value">{total:,}</div></div>
      <div class="card"><div class="label">اجمالي الحسابات</div><div class="value">{accounts_txt}</div></div>
      <div class="card"><div class="label">نسبة نجاح المكالمات</div><div class="value">{success_rate:.2f}%</div></div>
      <div class="card"><div class="label">متوسط مدة المكالمة</div><div class="value">{avg_dur_txt}</div></div>
    </div>

    <div class="grid-2">
      <div class="card-block">
        <h3 class="sec-title">تصنيف المكالمات</h3>
        <div class="legend">{success_legend}</div>
      </div>
      {duration_section}
    </div>

    {collector_section}
    {collector_table_html}
    {year_section}
    {incident_section}

    <div class="footer">شركة إجادة لتحصيل الديون — يعمل بدون إنترنت على الموبايل والكمبيوتر</div>
  </div>
</body>
</html>
"""

    safe_co = "".join(ch for ch in company_part if ch.isalnum() or ch in (" ", "-", "_")).strip().replace(" ", "_") or "report"
    safe_pe = "".join(ch for ch in period_part if ch.isalnum() or ch in (" ", "-", "_")).strip().replace(" ", "_") or "period"
    html_name = f"EJADA_{safe_co}_{safe_pe}_{report_date}.html"
    st.download_button(
        label="تحميل تقرير HTML (موبايل + كمبيوتر)",
        data=export_html(html_report).encode("utf-8"),
        file_name=html_name,
        mime="text/html",
        **_DL, **_W,
    )
    st.info(
        "على الآيفون: احفظ الملف في Files ثم افتحه من Safari. "
        "واتساب أحيانًا لا يعرض HTML مباشرة."
    )

    # ========== صف 1: تصنيف + ملخص + مدة ==========
    COLOR_OK, COLOR_BAD, COLOR_MID = SECONDARY, GRAY, PRIMARY   # من ألوان الشكل المختار

    r1c1, r1c2, r1c3 = st.columns([1.15, 1, 1.15])
    with r1c1, card("تصنيف المكالمات"):
        show(donut(["ناجحة", "غير ناجحة"], [success_count, fail_count], [COLOR_OK, COLOR_BAD],
                   center=f"<b>{success_rate:.1f}%</b>", h=300))
    with r1c2, card("ملخص تنفيذي"):
        ratio_txt = "مرتفع" if success_rate >= 70 else ("متوسط" if success_rate >= 50 else "منخفض")
        ratio_color = GOOD if success_rate >= 70 else (WARN if success_rate >= 50 else BAD)
        _lines = [
            f'مستوى النجاح: <b style="color:{ratio_color}">{ratio_txt}</b> ({success_rate:.1f}%)',
            f"مكالمات ناجحة: <b>{success_count:,}</b>",
            f"مكالمات غير ناجحة: <b>{fail_count:,}</b>",
            f"اجمالي المكالمات: <b>{total:,}</b>",
        ]
        if has_duration and len(duration):
            _lines.append(f"متوسط مدة المكالمة: <b>{duration.mean():.1f}</b> د")
        _lines.append(f"دبليكات متبقية: <b>{remaining_dups}</b>" if remaining_dups else "لا توجد دبليكات معلّمة")
        notes_list(_lines)
    with r1c3, card("متوسط مدة المكالمة حسب النتيجة (دقيقة)"):
        if has_duration and len(duration):
            avg_dur = df.groupby(success_col)[duration_col].mean()
            _lab = [("ناجحة", 1, COLOR_OK), ("غير ناجحة", 0, COLOR_BAD)]
            _lab = [x for x in _lab if x[1] in avg_dur.index]
            fig_avg = go.Figure(go.Bar(
                x=[x[0] for x in _lab], y=[avg_dur[x[1]] for x in _lab], width=0.5,
                marker=dict(color=[x[2] for x in _lab]), text=[f"{avg_dur[x[1]]:.1f}" for x in _lab],
                textposition="outside", cliponaxis=False, hovertemplate="%{x}: %{y:.1f} دقيقة<extra></extra>"))
            show(vbar_clean(fig_avg, max(avg_dur.max(), 1), 300))
        else:
            st.info("لا توجد بيانات مدة مكالمة")

    # ========== صف 2: تحليل المدة ==========
    if has_duration and len(duration):
        sec("تحليل مدة المكالمة")
        d1, d2 = st.columns([1.6, 1])
        with d1, card("عدد المكالمات حسب المدة (دقيقة)"):
            counts, bins = np.histogram(duration.dropna(), bins=20)
            fig_hist = go.Figure(go.Bar(
                x=0.5 * (bins[:-1] + bins[1:]), y=counts, text=[str(int(c)) if c > 0 else "" for c in counts],
                textposition="outside", cliponaxis=False, marker=dict(color=SECONDARY),
                hovertemplate="المدة ≈ %{x:.1f} د<br>العدد: %{y}<extra></extra>"))
            fig_hist.update_layout(bargap=0.08)
            show(vbar_clean(fig_hist, max(counts.max(), 1), 300))
        with d2, card("توزيع المدد"):
            short = int((duration <= 5).sum())
            mid = int(((duration > 5) & (duration <= 15)).sum())
            long_ = int((duration > 15).sum())
            show(donut(["5 دقايق أو أقل", "من 5 لـ 15 دقيقة", "أكتر من 15 دقيقة"], [short, mid, long_],
                       [COLOR_OK, COLOR_MID, COLOR_BAD], center=f"{len(duration):,}", h=300))
        kpi_row([
            dict(label="متوسط مدة المكالمات", value=f"{duration.mean():.1f}", sub="دقيقة"),
            dict(label="أقل مدة مكالمة", value=f"{duration.min():.1f}", sub="دقيقة"),
            dict(label="أعلى مدة مكالمة", value=f"{duration.max():.1f}", sub="دقيقة"),
            dict(label="الوسيط", value=f"{duration.median():.1f}", sub="دقيقة"),
        ])

    # ========== المكالمات الناجحة حسب سنة الإسناد / الحادث ==========
    def _year_chart(col, title, color, empty_msg):
        with card(title):
            _y = pd.to_datetime(df.loc[df[success_col] == 1, col], errors="coerce").dropna().dt.year.astype(int)
            if not len(_y):
                st.info(empty_msg)
                return
            by = _y.value_counts().sort_index()
            fig = go.Figure(go.Bar(
                x=[str(i) for i in by.index], y=by.values, marker=dict(color=color), text=[f"{v:,}" for v in by.values],
                textposition="outside", cliponaxis=False, hovertemplate="%{x}: %{y:,} مكالمة ناجحة<extra></extra>"))
            fig.update_layout(bargap=0.35)
            fig.update_xaxes(type="category")
            show(vbar_clean(fig, by.max(), 300))

    _years = [(c_, t_, k_, e_) for c_, t_, k_, e_ in (
        (assign_col, "عدد المكالمات الناجحة من سنة الإسناد", PRIMARY, "لا توجد مكالمات ناجحة بتاريخ إسناد صالح"),
        (incident_col, "عدد المكالمات الناجحة من سنين الحادث", SECONDARY, "لا توجد مكالمات ناجحة بتاريخ حادث صالح"),
    ) if c_ and c_ in df.columns]
    if _years:
        sec("المكالمات الناجحة حسب السنة")
        for _c, _y in zip(st.columns(len(_years)), _years):
            with _c:
                _year_chart(*_y)

    # ========== صف 3: أداء المحصلين ==========
    if collector_col and collector_col in df.columns:
        sec("أداء المحصلين")
        stats = (
            df.groupby(collector_col)
            .agg(اجمالي_المكالمات=(success_col, "count"), عدد_المكالمات_الناجحة=(success_col, "sum"))
            .reset_index()
        )
        stats["نسبة_النجاح"] = (
            stats["عدد_المكالمات_الناجحة"] / stats["اجمالي_المكالمات"] * 100
        ).round(2)
        if has_duration:
            avg_d = df.groupby(collector_col)[duration_col].mean().round(2)
            stats = stats.merge(avg_d.rename("متوسط_المدة"), left_on=collector_col, right_index=True, how="left")
        stats_desc = stats.sort_values("اجمالي_المكالمات", ascending=False)

        if len(stats_desc):
            most = stats_desc.iloc[0]
            best = stats_desc.sort_values("نسبة_النجاح", ascending=False).iloc[0]
            kpi_row([
                dict(label="الأكثر مكالمات", value=str(most[collector_col]), text=True, sub=f"<b>{int(most['اجمالي_المكالمات']):,}</b> مكالمة"),
                dict(label="أعلى نسبة نجاح", value=str(best[collector_col]), text=True, sub=f"<b>{best['نسبة_النجاح']}%</b>"),
                dict(label="إجمالي المكالمات الناجحة", value=f"{success_count:,}", sub=f"من <b>{total:,}</b> مكالمة"),
            ])
        left, right = st.columns(2)
        with left, card("المكالمات لكل محصل: الناجحة من الإجمالي"):
            show(part_hbar(stats_desc, collector_col, "اجمالي_المكالمات", "عدد_المكالمات_الناجحة", "إجمالي المكالمات", "الناجحة"))
        with right, card("نسبة نجاح كل محصل"):
            show(hbar(stats_desc, collector_col, "نسبة_النجاح", SECONDARY, text_fmt="{:.1f}%", max_rows=None,
                      h=_row_h(len(stats_desc)) + 40))

        display_df = stats_desc.rename(columns={
            collector_col: "المحصل",
            "اجمالي_المكالمات": "اجمالي المكالمات",
            "عدد_المكالمات_الناجحة": "المكالمات الناجحة",
            "نسبة_النجاح": "نسبة النجاح %",
            "متوسط_المدة": "متوسط المدة"
        })
        df_view(display_df, height=min(420, 40 + 35 * len(display_df)), progress_cols={"نسبة النجاح %": 100})

    # ========== توزيع زمني لو فيه تاريخ ==========
    if created_col and created_col in df.columns:
        tmp = df.copy()
        tmp[created_col] = pd.to_datetime(tmp[created_col], errors="coerce")
        tmp = tmp.dropna(subset=[created_col])
        if len(tmp):
            sec("التوزيع الزمني للإفادات")
            _day = tmp[created_col].dt.normalize()
            by_day = tmp.groupby(_day).agg(n=(success_col, "count"), ok=(success_col, "sum"))
            by_day["r"] = (by_day["ok"] / by_day["n"] * 100).round(1)
            _dl = [f"{d_:%Y-%m-%d}" for d_ in by_day.index]
            _few = len(by_day) <= 16   # الأرقام فوق الأعمدة بس لو الأيام قليلة
            t1, t2 = st.columns(2)
            with t1, card("عدد الإفادات حسب اليوم"):
                fig_day = go.Figure(go.Bar(x=_dl, y=by_day["n"], marker=dict(color=SECONDARY), text=by_day["n"] if _few else None,
                                           textposition="outside" if _few else None, cliponaxis=False,
                                           hovertemplate="%{x}: %{y:,}<extra></extra>"))
                fig_day.update_xaxes(type="category", tickvals=_dl if _few else None, ticktext=[x[5:] for x in _dl] if _few else None)
                show(vbar_clean(fig_day, by_day["n"].max(), 280, labels=_few))
            with t2, card("عدد الإفادات حسب الساعة"):
                by_hour = tmp.groupby(tmp[created_col].dt.hour).size()
                fig_hour = go.Figure(go.Bar(x=[f"{int(h_)}:00" for h_ in by_hour.index], y=by_hour.values, marker=dict(color=SECONDARY),
                                            text=by_hour.values, textposition="outside", cliponaxis=False,
                                            hovertemplate="%{x}: %{y:,}<extra></extra>"))
                fig_hour.update_xaxes(type="category")
                show(vbar_clean(fig_hour, by_hour.max(), 280))
            with card("نسبة النجاح حسب اليوم"):
                fig_sr = go.Figure(go.Bar(x=_dl, y=by_day["r"], marker=dict(color=SECONDARY),
                                          text=[f"{v:.1f}%" for v in by_day["r"]] if _few else None,
                                          textposition="outside" if _few else None, cliponaxis=False,
                                          hovertemplate="%{x}: %{y:.1f}%<extra></extra>"))
                fig_sr.update_xaxes(type="category")
                show(vbar_clean(fig_sr, by_day["r"].max(), 230, labels=_few))

    st.caption("شركة إجادة لتحصيل الديون — تقرير متابعة نشاط المحصلين")


# ============================================================
# المرحلة 3: دمج شيتات مصنّفة + Pivot + تحميل
# ============================================================
elif mode.startswith("③"):

    uploaded_files = st.file_uploader(
        "ارفع الشيتات المصنّفة (واحد أو أكثر)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        key="merge_upload"
    )

    if not uploaded_files:
        st.info("ارفع شيت أو أكثر بعد التصنيف عشان ندمجهم ونطلع Pivot")
        st.stop()

    def _score_sheet_merge(xl, name):
        try:
            tmp = pd.read_excel(xl, sheet_name=name, nrows=30)
            tmp = tmp.dropna(axis=1, how="all")
            cols = [str(c).strip().lower() for c in tmp.columns]
            score = len(cols)
            for kw in ["ناجحه", "ناجح", "notes", "محصل", "collector", "created", "مدة", "account", "اكونت"]:
                if any(kw in c for c in cols):
                    score += 15
            if len(cols) <= 2:
                score -= 20
            joined = " ".join(cols)
            if "count of" in joined or "تقرير" in joined:
                score -= 25
            return score
        except Exception:
            return -999

    def _norm_key(name):
        """توحيد شكل اسم العمود للمقارنة (ة→ه، تشكيل مبسّط)"""
        s = str(name).strip()
        s = s.replace("ة", "ه").replace("ى", "ي")
        s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
        s = " ".join(s.split())
        return s.lower()

    def _unify_columns(frame):
        """توحيد الأعمدة المترادفة داخل كل شيت (ناجحه/ناجحة/…) قبل الدمج"""
        frame = frame.copy()
        frame.columns = frame.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)

        # مجموعات مترادفات → الاسم الموحّد
        groups = {
            "ناجحه": [
                "ناجحه", "ناجحة", "ناجح", "نجاح", "success", "successful",
                "classification", "تصنيف", "نتيجه", "نتيجة"
            ],
            "مدة المكالمة": ["مدة المكالمة", "مده المكالمه", "المدة", "المده", "duration", "call duration"],
            "الوقت": ["الوقت", "وقت", "time"],
            "دبليكات": ["دبليكات", "دوبليكيت", "duplicate", "duplicates"],
        }

        # ابحث عن أعمدة تطابق كل مجموعة واجمعها في عمود واحد
        used = set()
        for target, aliases in groups.items():
            alias_keys = {_norm_key(a) for a in aliases}
            matched = []
            for c in frame.columns:
                if c in used or c == "__مصدر_الملف__":
                    continue
                ck = _norm_key(c)
                # تطابق تام أو يحتوي كلمة ناجح/success للنجاح فقط
                if ck in alias_keys:
                    matched.append(c)
                elif target == "ناجحه" and ("ناجح" in ck or ck == "success"):
                    matched.append(c)
            if not matched:
                continue
            # ادمج القيم: أول قيمة غير فارغة من الأعمدة المتطابقة
            series = frame[matched[0]]
            for c in matched[1:]:
                series = series.combine_first(frame[c])
            frame = frame.drop(columns=matched)
            frame[target] = series
            used.add(target)

        return frame

    def _read_file_merge(file_obj, filename):
        xl = pd.ExcelFile(file_obj)
        scored = sorted(((_score_sheet_merge(xl, n), n) for n in xl.sheet_names), reverse=True)
        sheet = scored[0][1]
        df_local = None
        for hdr in [0, 1, 2, 3, 4, 5]:
            trial = pd.read_excel(xl, sheet_name=sheet, header=hdr)
            trial = trial.dropna(axis=1, how="all")
            trial.columns = trial.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
            unnamed = [c for c in trial.columns if str(c).startswith("Unnamed")]
            trial = trial.drop(columns=unnamed, errors="ignore")
            if len(trial.columns) < 2:
                continue
            hits = sum(
                1 for c in trial.columns
                for kw in ["ناجحه", "ناجح", "notes", "محصل", "collector", "created", "مدة", "account"]
                if kw in str(c).lower()
            )
            if hits >= 1 or (len(trial.columns) >= 4 and hdr == 0):
                df_local = trial
                break
            if df_local is None or len(trial.columns) > len(df_local.columns):
                df_local = trial
        if df_local is None:
            df_local = pd.read_excel(xl, sheet_name=sheet)
            df_local.columns = df_local.columns.astype(str).str.strip()
        df_local = _unify_columns(df_local)
        df_local["__مصدر_الملف__"] = filename
        return df_local, sheet

    frames, logs = [], []
    for f in uploaded_files:
        try:
            part, sheet = _read_file_merge(f, f.name)
            frames.append(part)
            logs.append({"الملف": f.name, "الشيت": sheet, "الصفوف": len(part), "الأعمدة": len(part.columns) - 1})
        except Exception as e:
            st.error(f"تعذر قراءة {f.name}: {e}")

    if not frames:
        st.error("لم يتم قراءة أي ملف")
        st.stop()

    df = pd.concat(frames, ignore_index=True, sort=False)
    df.columns = df.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    # توحيد نهائي بعد الدمج لو فضلت أعمدة متشابهة
    df = _unify_columns(df)
    df = apply_global_exclusion(df)

    st.success(f"تم دمج **{len(uploaded_files)}** ملف — الإجمالي **{len(df):,}** صف")
    df_show(pd.DataFrame(logs))

    all_cols = ["— لا يوجد —"] + [c for c in df.columns if c != "__مصدر_الملف__"]

    def _def(cands, kws=None):
        found = find_column(df, cands, kws)
        return all_cols.index(found) if found and found in all_cols else 0

    _map = st.expander("أعمدة الـ Pivot (عدّلها لو في غلط)", expanded=True)
    c1, c2, c3 = _map.columns(3)
    with c1:
        collector_col = st.selectbox(
            "عمود المحصل", all_cols,
            index=_def(["Collector", "اسم المحصل", "المحصل"], ["محصل", "collector", "agent"])
        )
        success_col = st.selectbox(
            "عمود النتيجة (ناجحه)", all_cols,
            index=_def(["ناجحه", "ناجحة", "success"], ["ناجح", "success"])
        )
    with c2:
        account_col = st.selectbox(
            "عمود رقم الحساب", all_cols,
            index=_def(["Customer Account Number", "Account", "رقم الاكونت", "رقم الحساب"], ["ACCOUNT", "اكونت", "حساب"])
        )
        duration_col = st.selectbox(
            "عمود مدة المكالمة", all_cols,
            index=_def(["مدة المكالمة", "المدة"], ["مدة", "duration"])
        )
    with c3:
        created_col = st.selectbox(
            "عمود التاريخ", all_cols,
            index=_def(["Created on", "CREATED ON", "Created On"], ["CREATED", "تاريخ"])
        )
        notes_col = st.selectbox(
            "عمود الإفادة (اختياري)", all_cols,
            index=_def(["Notes", "ملاحظات", "الإفادة"], ["notes", "ملاحظة"])
        )

    def _cl(v):
        return None if v == "— لا يوجد —" else v

    collector_col = _cl(collector_col)
    success_col = _cl(success_col)
    account_col = _cl(account_col)
    duration_col = _cl(duration_col)
    created_col = _cl(created_col)
    notes_col = _cl(notes_col)

    if not run_button("دمج + إنشاء Pivot + تحميل", uploaded_files, "run_merge", **_W):
        st.stop()
    df, _who = collector_filter(df, "flt_merge", collector_col)

    work = df.copy()

    # تطبيع عمود النجاح إن وجد
    if success_col:
        raw_s = work[success_col]
        if raw_s.dtype == object:
            mapped = raw_s.astype(str).str.strip().str.lower().map({
                "1": 1, "0": 0, "نعم": 1, "لا": 0, "true": 1, "false": 0,
                "ناجحة": 1, "غير ناجحة": 0, "yes": 1, "no": 0
            })
            work[success_col] = pd.to_numeric(mapped, errors="coerce").fillna(
                pd.to_numeric(raw_s, errors="coerce")
            ).fillna(0).astype(int)
        else:
            work[success_col] = pd.to_numeric(raw_s, errors="coerce").fillna(0).astype(int)

    if duration_col:
        work[duration_col] = pd.to_numeric(work[duration_col], errors="coerce")

    # ---- Pivot المحصلين ----
    pivot_collector = None
    if collector_col:
        agg = {collector_col: "count"}
        rename_map = {collector_col: "اجمالي المكالمات"}
        if success_col:
            work["_ناجحة_"] = (work[success_col] == 1).astype(int)
            agg["_ناجحة_"] = "sum"
        if account_col:
            # نستخدم nunique عبر groupby منفصل
            pass
        if duration_col:
            agg[duration_col] = "mean"

        g = work.groupby(collector_col, dropna=False)
        pivot_collector = g.size().reset_index(name="اجمالي المكالمات")

        if success_col:
            ok = g["_ناجحة_"].sum().reset_index(name="المكالمات الناجحة")
            pivot_collector = pivot_collector.merge(ok, on=collector_col, how="left")
            pivot_collector["المكالمات غير الناجحة"] = (
                pivot_collector["اجمالي المكالمات"] - pivot_collector["المكالمات الناجحة"]
            )
            pivot_collector["نسبة النجاح %"] = (
                pivot_collector["المكالمات الناجحة"] / pivot_collector["اجمالي المكالمات"] * 100
            ).round(2)

        if account_col:
            acc = g[account_col].nunique().reset_index(name="اجمالي الحسابات")
            pivot_collector = pivot_collector.merge(acc, on=collector_col, how="left")

        if duration_col:
            dur = g[duration_col].mean().reset_index(name="متوسط مدة المكالمة")
            pivot_collector = pivot_collector.merge(dur, on=collector_col, how="left")
            pivot_collector["متوسط مدة المكالمة"] = pivot_collector["متوسط مدة المكالمة"].round(2)

        pivot_collector = pivot_collector.rename(columns={collector_col: "المحصل"})
        pivot_collector = pivot_collector.sort_values("اجمالي المكالمات", ascending=False)

        # صف إجمالي
        total_row = {"المحصل": "الإجمالي"}
        total_row["اجمالي المكالمات"] = int(pivot_collector["اجمالي المكالمات"].sum())
        if "المكالمات الناجحة" in pivot_collector.columns:
            total_row["المكالمات الناجحة"] = int(pivot_collector["المكالمات الناجحة"].sum())
            total_row["المكالمات غير الناجحة"] = int(pivot_collector["المكالمات غير الناجحة"].sum())
            total_row["نسبة النجاح %"] = round(
                total_row["المكالمات الناجحة"] / total_row["اجمالي المكالمات"] * 100, 2
            ) if total_row["اجمالي المكالمات"] else 0
        if "اجمالي الحسابات" in pivot_collector.columns and account_col:
            total_row["اجمالي الحسابات"] = int(work[account_col].nunique())
        if "متوسط مدة المكالمة" in pivot_collector.columns and duration_col:
            total_row["متوسط مدة المكالمة"] = round(float(work[duration_col].mean()), 2)
        pivot_collector = pd.concat([pivot_collector, pd.DataFrame([total_row])], ignore_index=True)

    # ---- Pivot يومي إن وجد تاريخ ----
    pivot_daily = None
    if created_col and created_col in work.columns:
        work["_تاريخ_"] = pd.to_datetime(work[created_col], errors="coerce")
        tmp = work.dropna(subset=["_تاريخ_"]).copy()
        if len(tmp):
            tmp["_يوم_"] = tmp["_تاريخ_"].dt.date
            daily = tmp.groupby("_يوم_").size().reset_index(name="اجمالي المكالمات")
            if success_col:
                daily_ok = tmp.groupby("_يوم_")["_ناجحة_"].sum().reset_index(name="المكالمات الناجحة")
                daily = daily.merge(daily_ok, on="_يوم_", how="left")
                daily["نسبة النجاح %"] = (
                    daily["المكالمات الناجحة"] / daily["اجمالي المكالمات"] * 100
                ).round(2)
            daily = daily.rename(columns={"_يوم_": "اليوم"}).sort_values("اليوم")
            pivot_daily = daily

    # عرض
    st.markdown("##### معاينة البيانات المدموجة")
    df_show(work.drop(columns=["__مصدر_الملف__"], errors="ignore").head(20))

    if pivot_collector is not None:
        st.markdown("##### Pivot — حسب المحصل")
        df_show(pivot_collector)

    if pivot_daily is not None:
        st.markdown("##### Pivot — حسب اليوم")
        df_show(pivot_daily)

    # تحميل
    today = datetime.today().strftime("%Y-%m-%d")
    out_name = f"EJADA_merged_pivot_{today}.xlsx"
    export_df = work.drop(columns=["_ناجحة_", "_تاريخ_", "_يوم_"], errors="ignore")

    with pd.ExcelWriter(out_name, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="البيانات المدموجة")
        if pivot_collector is not None:
            pivot_collector.to_excel(writer, index=False, sheet_name="Pivot المحصلين")
        if pivot_daily is not None:
            pivot_daily.to_excel(writer, index=False, sheet_name="Pivot يومي")
        # ملخص سريع
        summary = pd.DataFrame([
            {"البند": "عدد الملفات", "القيمة": len(uploaded_files)},
            {"البند": "اجمالي الصفوف", "القيمة": len(export_df)},
            {"البند": "اجمالي المكالمات", "القيمة": len(export_df)},
            {"البند": "اجمالي الحسابات", "القيمة": int(export_df[account_col].nunique()) if account_col else "—"},
            {"البند": "المكالمات الناجحة", "القيمة": int((work[success_col] == 1).sum()) if success_col else "—"},
            {"البند": "نسبة النجاح %", "القيمة": round(float((work[success_col] == 1).mean() * 100), 2) if success_col else "—"},
        ])
        summary.to_excel(writer, index=False, sheet_name="ملخص")

    with open(out_name, "rb") as f:
        st.download_button(
            "تحميل الشيت المدموج + الـ Pivot",
            data=f,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            **_DL, **_W
        )
    st.success("جاهز — الملف فيه: البيانات المدموجة + Pivot المحصلين + Pivot يومي + ملخص")


# ============================================================
# ④ الوعود
# ============================================================
elif mode.startswith("④"):
    tab_stand, tab_broken = st.tabs(["الوعود القائمة", "الوعود المكسورة"])
    SALES_CANDS = ["Sales Person", "SalesPerson", "Create By", "Created By", "Collector", "المحصل", "المحصّل"]
    SUB_CANDS = ["Sub State", "SubState", "الحالة الفرعية"]
    DUE_CANDS = ["Follow up Due Date", "Follow Up Due Date", "Due Date", "تاريخ المتابعة"]
    NET_CANDS = ["Net Amount", "NetAmount", "صافي المبلغ", "مبلغ المديونية"]
    TARGET_SUB = "واعد بالسداد"

    def _run_promises(uploaded, due_mode, label):
        df, sheet = _ops_read_excel(uploaded)
        sales_col = _ops_find_col(df, SALES_CANDS)
        df, _who = collector_filter(df, f"flt_prom_{due_mode}", sales_col)
        sub_col = _ops_find_col(df, SUB_CANDS)
        due_col = _ops_find_col(df, DUE_CANDS)
        net_col = _ops_find_col(df, NET_CANDS)
        missing = [n for n, c in [("المحصل", sales_col), ("Sub State", sub_col), ("Due Date", due_col)] if not c]
        if missing:
            st.error("أعمدة ناقصة: " + ", ".join(missing))
            st.write("الأعمدة الموجودة:", list(df.columns))
            return
        work = df[df[sub_col].astype(str).str.strip() == TARGET_SUB].copy()
        due_dates = work[due_col].map(_ops_parse_date)
        today = datetime.today().date()
        if due_mode == "today":
            work = work[due_dates == today].copy()
            mode_txt = f"تاريخ المتابعة = اليوم ({today})"
        else:
            work = work[due_dates.apply(lambda d: d is not None and d < today)].copy()
            mode_txt = f"تاريخ المتابعة قبل اليوم (< {today})"
        st.info(f"{mode_txt} | الشيت: {sheet}")
        _k = [dict(label=label, value=f"{len(work):,}", color=GOOD if due_mode == "today" else VIOLET)]
        if net_col:
            net_sum = pd.to_numeric(work[net_col], errors="coerce").fillna(0).sum()
            _k.append(dict(label="إجمالي المديونية", value=f"{net_sum:,.0f}"))
        kpi_row(_k + [dict(label="عدد المحصلين", value=f"{work[sales_col].nunique()}")])
        if len(work) == 0:
            st.warning("لا توجد نتائج بهذه الفلاتر")
            return
        summary = work.groupby(sales_col).size().reset_index(name=label)
        if net_col:
            amounts = pd.to_numeric(work[net_col], errors="coerce").fillna(0)
            amt = work.assign(_amt=amounts).groupby(sales_col)["_amt"].sum().reset_index(name="المديونية")
            summary = summary.merge(amt, on=sales_col, how="left")
        summary = summary.sort_values(label, ascending=False)
        df_show(summary)
        df_show(work.head(50))
        _ops_to_excel_download({"التفاصيل": work, "تجميع المحصلين": summary}, f"EJADA_{label}_{datetime.today().strftime('%Y-%m-%d')}.xlsx")

    with tab_stand:
        up = st.file_uploader("ملف المحفظة — وعود قائمة", type=["xlsx", "xls"], key="prom_stand")
        if up and run_button("تحليل الوعود القائمة", up, "btn_stand"):
            _run_promises(up, "today", "الوعود القائمة")
    with tab_broken:
        up2 = st.file_uploader("ملف المحفظة — وعود مكسورة", type=["xlsx", "xls"], key="prom_broken")
        if up2 and run_button("تحليل الوعود المكسورة", up2, "btn_broken"):
            _run_promises(up2, "before", "الوعود المكسورة")

# ============================================================
# ⑤ الإهمال
# ============================================================
elif mode.startswith("⑤"):

    # زي الأصلي: زرّين — إهمال / متابعة
    m1, m2 = st.columns(2)
    if "neglect_mode" not in st.session_state:
        st.session_state["neglect_mode"] = "neglect"
    with m1:
        if st.button(
            "الإهمال (أول مرة)",
            **_W,
            type="primary" if st.session_state["neglect_mode"] == "neglect" else "secondary",
            key="neg_mode_first",
        ):
            st.session_state["neglect_mode"] = "neglect"
            st.rerun()
    with m2:
        if st.button(
            "متابعة الإهمال",
            **_W,
            type="primary" if st.session_state["neglect_mode"] == "followup" else "secondary",
            key="neg_mode_follow",
        ):
            st.session_state["neglect_mode"] = "followup"
            st.rerun()

    st.divider()

    SALES_CANDS = ["Sales Person", "SalesPerson", "Create By", "Created By", "Collector", "المحصل", "المحصّل"]
    SUB_CANDS = ["Sub State", "SubState", "الحالة الفرعية"]
    DUE_CANDS = ["Follow up Due Date", "Follow Up Due Date", "Due Date", "تاريخ المتابعة"]
    LAST_CANDS = [
        "Follow up Last Date", "Follow Up Last Date", "Followup Last Date",
        "Last Follow Up", "Last Follow-up", "تاريخ آخر متابعة", "تاريخ اخر متابعة", "آخر متابعة",
    ]
    NET_CANDS = ["Net Amount", "NetAmount", "صافي المبلغ", "مبلغ المديونية"]
    ACC_CANDS = ["Customer Account Number", "Account Number", "Account ID", "Claim", "رقم الحساب", "رقم المطالبة"]
    DEFAULT_STATES = [
        "واعد بالسداد",
        "تم الاتصال",
        "تم الاتصال واتساب",
        "جدولة",
        "اعفاء بانتظار المستند",
        "إعفاء بانتظار المستند",
        "إعفاء || بإنتظار المستند",
        "رافض السداد",
        "رافض السداد نهائيا",
        "مسجون",
        "مسافر",
        "لا يرد",
        "لا يرد مع التكرار",
        "لايرد مع التكرار",
        "مغلق مع التكرار",
        "تم ابلاغ العميل اتصال",
        "تم ابلاغ العميل - اتصال",
        "تم ابلاغ العميل واتساب",
        "تم ابلاغ العميل - واتساب",
        "تم ابلاغ العميل - واتسب",
    ]

    # -------------------- أول مرة --------------------
    if st.session_state["neglect_mode"] == "neglect":
        st.caption(
            "من المحفظة: حالات Sub State المحددة + تاريخ المتابعة ≠ اليوم + "
            "مرّ على آخر متابعة أكثر من 7 أيام"
        )
        up = st.file_uploader("ملف المحفظة", type=["xlsx", "xls", "csv"], key="neg_first_file")

        if up is not None:
            df, sheet = _ops_read_excel(up)
            sales_col = _ops_find_col(df, SALES_CANDS)
            sub_col = _ops_find_col(df, SUB_CANDS)
            due_col = _ops_find_col(df, DUE_CANDS)
            last_col = _ops_find_col(df, LAST_CANDS)
            net_col = _ops_find_col(df, NET_CANDS)

            missing = [n for n, c in [("المحصل", sales_col), ("Sub State", sub_col), ("Follow up Due Date", due_col)] if not c]
            if missing:
                st.error("أعمدة ناقصة: " + ", ".join(missing))
                st.write(list(df.columns))
                st.stop()

            # كل الحالات الموجودة في الملف عشان تختار منها
            file_states = sorted({str(x).strip() for x in df[sub_col].dropna().tolist() if str(x).strip() and str(x).strip().lower() != "nan"})
            default_sel = [s for s in DEFAULT_STATES if s in file_states] or file_states[: min(9, len(file_states))]
            selected_states = st.multiselect(
                "حالات Sub State المستهدفة للإهمال",
                options=[BLANK_LABEL] + file_states,
                default=[BLANK_LABEL] + default_sel,
                key="neg_states_dyn",
            )

            if run_button("استخراج تقرير الإهمال", up, "btn_neg_first"):
                if not selected_states:
                    st.error("اختَر حالة واحدة على الأقل")
                    st.stop()

                df, _who = collector_filter(df, "flt_neglect", sales_col)
                today = datetime.today().date()
                total0 = len(df)
                _sub_s = df[sub_col].astype(str).str.strip()
                _blank_ok = BLANK_LABEL in selected_states
                work = df[_sub_s.isin(selected_states) | (blank_mask(df[sub_col]) & _blank_ok)].copy()
                after_sub = len(work)

                # 1) استبعاد Follow up Due Date == اليوم
                due_dates = [_ops_parse_date(v) for v in work[due_col]]
                work = work[[d != today for d in due_dates]].copy()
                after_due = len(work)

                # 2) فرق الأيام من Follow up Last Date — أكتر من 7 أيام
                if last_col:
                    last_dates = [_ops_parse_date(v) for v in work[last_col]]
                    # زي الأصلي: لو مفيش تاريخ → 0 (وبالتالي يتشال لأن مش > 7)
                    days = [(today - d).days if d else 0 for d in last_dates]
                    work = work.copy()
                    work["فرق_الأيام"] = days
                    work = work[work["فرق_الأيام"] > 7].copy()
                else:
                    work = work.copy()
                    work["فرق_الأيام"] = 0
                    st.warning("عمود Follow up Last Date غير موجود — لازم يكون موجود لحساب فرق الأيام")
                    work = work.iloc[0:0].copy()
                after_days = len(work)

                st.info(
                    f"الشيت: {sheet} | اليوم: {today}\n\n"
                    f"من الملف: **{total0:,}** ← بعد فلتر الحالات: **{after_sub:,}** ← "
                    f"بعد استبعاد متابعته اليوم: **{after_due:,}** ← أكتر من 7 أيام: **{after_days:,}**"
                )

                _k = [dict(label="حالات الإهمال", value=f"{len(work):,}", color=WARN),
                      dict(label="عدد المحصلين", value=f"{work[sales_col].nunique() if len(work) else 0}")]
                if net_col and len(work):
                    _k.append(dict(label="إجمالي المديونية", value=f"{pd.to_numeric(work[net_col], errors='coerce').fillna(0).sum():,.0f}"))
                if len(work) and "فرق_الأيام" in work.columns:
                    _k.append(dict(label="متوسط أيام الإهمال", value=f"{pd.to_numeric(work['فرق_الأيام'], errors='coerce').mean():.1f}", sub="يوم", color=WARN))
                kpi_row(_k)

                if len(work) == 0:
                    st.warning("لا توجد حالات إهمال بهذه الشروط")
                else:
                    summary = (
                        work.groupby(sales_col).size()
                        .reset_index(name="عدد حالات الإهمال")
                        .sort_values("عدد حالات الإهمال", ascending=False)
                    )
                    st.markdown("##### تجميع حسب المحصل")
                    df_show(summary)
                    st.markdown("##### تفاصيل الحالات")
                    df_show(work)
                    _ops_to_excel_download(
                        {"تقرير الإهمال": work, "تجميع المحصلين": summary},
                        f"EJADA_neglect_{today}.xlsx",
                    )

    # -------------------- متابعة --------------------
    else:
        st.caption(
            "تقرير إهمال قديم + محفظة حديثة ← تحديث تاريخ آخر متابعة + "
            "تم التغطية إذا مرّ أقل من 8 أيام"
        )
        c1, c2 = st.columns(2)
        with c1:
            new_f = st.file_uploader("محفظة اليوم الحديثة", type=["xlsx", "xls", "csv"], key="neg_new")
        with c2:
            old_f = st.file_uploader("تقرير الإهمال القديم", type=["xlsx", "xls", "csv"], key="neg_old")

        if new_f and old_f and run_button("بدء المطابقة ومتابعة الإهمال", [new_f, old_f], "btn_neg_follow"):
            df_new, _ = _ops_read_excel(new_f)
            df_old, _ = _ops_read_excel(old_f)
            acc_new = _ops_find_col(df_new, ACC_CANDS)
            acc_old = _ops_find_col(df_old, ACC_CANDS)
            last_new = _ops_find_col(df_new, LAST_CANDS)

            if not acc_new or not acc_old:
                st.error("تعذر إيجاد عمود رقم الحساب/المطالبة للمطابقة")
                st.write("المحفظة الحديثة:", list(df_new.columns))
                st.write("تقرير الإهمال:", list(df_old.columns))
                st.stop()
            if not last_new:
                st.error("تعذر إيجاد Follow up Last Date في المحفظة الحديثة")
                st.write(list(df_new.columns))
                st.stop()

            def _norm_id(v):
                s = str(v).strip()
                if s.lower() in {"nan", "none", ""}:
                    return ""
                if s.endswith(".0"):
                    s = s[:-2]
                return s

            # XLOOKUP: أكبر تاريخ آخر متابعة لكل حساب من المحفظة الحديثة
            lookup = {}
            for _, row in df_new.iterrows():
                k = _norm_id(row[acc_new])
                d = _ops_parse_date(row[last_new])
                if k and d and (k not in lookup or d > lookup[k]):
                    lookup[k] = d

            df_old, _who = collector_filter(df_old, "flt_neg_follow")
            result = df_old.copy()
            target_col = "تاريخ اخر متابعة"
            result[target_col] = result[acc_old].map(lambda x: lookup.get(_norm_id(x)))
            today = datetime.today().date()
            result["فرق_الأيام"] = result[target_col].map(lambda v: (today - v).days if v else None)
            # زي الأصلي: أقل من 8 أيام = تم التغطية
            result["حالة_التغطية"] = result["فرق_الأيام"].map(
                lambda d: "تم التغطية" if d is not None and d < 8 else "لم يتم التغطية"
            )

            covered = int((result["حالة_التغطية"] == "تم التغطية").sum())
            not_cov = int((result["حالة_التغطية"] == "لم يتم التغطية").sum())
            kpi_row([dict(label="إجمالي الحالات", value=f"{len(result):,}"),
                     dict(label="تم التغطية", value=f"{covered:,}", bar=rpct(covered, len(result)), color=GOOD),
                     dict(label="لم يتم التغطية", value=f"{not_cov:,}", bar=rpct(not_cov, len(result)), color=BAD)])
            df_show(result)
            _ops_to_excel_download(
                {"متابعة الإهمال": result},
                f"EJADA_neglect_followup_{today}.xlsx",
            )

# ============================================================
# ⑥ الجدولة المتعثرة
# ============================================================
elif mode.startswith("⑥"):
    wallet_f = st.file_uploader("ملف المحفظة", type=["xlsx", "xls"], key="sched_wallet")
    pay_f = st.file_uploader("ملف السدادات (اختياري)", type=["xlsx", "xls"], key="sched_pay")
    SUB_CANDS = ["Sub State", "SubState", "الحالة الفرعية"]
    DEB_CANDS = ["Debitor", "Debtor", "رقم المدين", "المدين"]
    ACC_CANDS = ["Customer Account Number", "Account Number", "رقم الحساب"]
    PAY_DATE_CANDS = ["Date of Creation", "Payment Date", "Creation Date", "تاريخ السداد", "تاريخ الإنشاء"]
    if wallet_f and run_button("تحليل الجدولة", [wallet_f, pay_f], "btn_sched"):
        df_w, _ = _ops_read_excel(wallet_f)
        sub_col = _ops_find_col(df_w, SUB_CANDS)
        deb_col = _ops_find_col(df_w, DEB_CANDS) or _ops_find_col(df_w, ACC_CANDS)
        if not sub_col or not deb_col:
            st.error("محتاج Sub State و Debitor/Account")
            st.write(list(df_w.columns))
            st.stop()
        df_w, _who = collector_filter(df_w, "flt_sched")
        sched = df_w[df_w[sub_col].astype(str).str.strip() == "جدولة"].copy()
        last_pay = {}
        if pay_f:
            df_p, _ = _ops_read_excel(pay_f)
            p_deb = _ops_find_col(df_p, DEB_CANDS) or _ops_find_col(df_p, ACC_CANDS)
            p_date = _ops_find_col(df_p, PAY_DATE_CANDS)
            if p_deb and p_date:
                for _, row in df_p.iterrows():
                    k = str(row[p_deb]).strip()
                    d = _ops_parse_date(row[p_date])
                    if k and d and (k not in last_pay or d > last_pay[k]):
                        last_pay[k] = d
        today = datetime.today().date()
        sched["تاريخ_آخر_سداد"] = sched[deb_col].map(lambda x: last_pay.get(str(x).strip()))
        sched["أيام_منذ_آخر_سداد"] = sched["تاريخ_آخر_سداد"].map(lambda d: (today - d).days if d else None)
        sched["حالة_الجدولة"] = sched["أيام_منذ_آخر_سداد"].map(
            lambda d: "منتظمة" if d is not None and d <= 60 else ("متعثرة" if d is not None else "بدون سداد")
        )
        _st = sched["حالة_الجدولة"].value_counts()
        kpi_row([dict(label="إجمالي الجدولة", value=f"{len(sched):,}")] + [
            dict(label=t, value=f"{int(_st.get(t, 0)):,}", bar=rpct(int(_st.get(t, 0)), len(sched)), color=c_)
            for t, c_ in (("منتظمة", GOOD), ("متعثرة", BAD), ("بدون سداد", WARN))])
        df_show(sched.head(100))
        _ops_to_excel_download({"الجدولة": sched}, f"EJADA_schedule_{today}.xlsx")

# ============================================================
# ⑦ أخطاء الحالات
# ============================================================
elif mode.startswith("⑦"):

    if "case_mode" not in st.session_state:
        st.session_state["case_mode"] = "scan"
    m1, m2 = st.columns(2)
    with m1:
        if st.button(
            "فحص أخطاء الحالات",
            **_W,
            type="primary" if st.session_state["case_mode"] == "scan" else "secondary",
            key="case_mode_scan",
        ):
            st.session_state["case_mode"] = "scan"
            st.rerun()
    with m2:
        if st.button(
            "متابعة أخطاء الحالات",
            **_W,
            type="primary" if st.session_state["case_mode"] == "followup" else "secondary",
            key="case_mode_follow",
        ):
            st.session_state["case_mode"] = "followup"
            st.rerun()

    st.divider()

    SUB_CANDS = ["Sub State", "SubState", "الحالة الفرعية"]
    PAY_CANDS = ["Payment", "Paid Amount", "المبلغ المدفوع"]
    NET_CANDS = ["Net Amount", "NetAmount", "صافي المبلغ"]
    ACC_CANDS = [
        "Customer Account Number", "Account Number", "Account ID", "Claim",
        "رقم الحساب", "رقم المطالبة", "Debitor", "Debtor", "رقم المدين",
    ]
    MUST_POSITIVE = {"جدولة", "سدد كامل المديونية"}

    def _norm_id(v):
        s = str(v).strip()
        if s.lower() in {"nan", "none", ""}:
            return ""
        if s.endswith(".0"):
            s = s[:-2]
        return s

    _AR_JUNK = re.compile(r"[\u0640\u064B-\u065F\u0670\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
    DISCOUNT_WORDS = ("خصم", "خصوم", "تخفيض")  # ضيف أي كلمة تانية بتستخدموها للخصم

    def _state_key(value):
        """توحيد النص: شيل التطويل والتشكيل والحروف المخفية + توحيد الهمزات والتاء المربوطة"""
        s = unicodedata.normalize("NFKC", str(value or ""))
        s = _AR_JUNK.sub("", s)
        for a, b in (("ة", "ه"), ("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ى", "ي")):
            s = s.replace(a, b)
        return " ".join(s.split()).lower()

    def _num(v):
        """تحويل آمن لرقم: الفاضي/النص غير الرقمي = 0 (بيدعم الفاصلة والأرقام العربي)"""
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            return 0.0
        if isinstance(v, str):
            v = v.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")).replace(",", "").strip()
        n = pd.to_numeric(v, errors="coerce")
        return 0.0 if pd.isna(n) else float(n)

    def _match_payment_state(value):
        """تصنيف Sub State لحالة سداد/جدولة معروفة (مع أو بدون خصم)"""
        key = _state_key(value)
        if not key:
            return None
        disc = any(w in key for w in DISCOUNT_WORDS)
        closed = "مقفل" in key or "مغلق" in key
        paid = ("سدد" in key or "سداد" in key) and ("مديون" in key or "كامل" in key)
        partial = "جزء" in key or "جزئ" in key

        if "مسبق" in key and ("سدد" in key or "سداد" in key):
            return "مسدد مسبقًا"
        if "جدوله" in key and closed:
            return "جدولة مقفلة بخصم" if disc else "جدولة مقفلة"
        if paid and partial:  # سداد جزئي: حالة سداد عادية، من غير فحص على المتبقي
            return "سداد جزئي"
        if paid:
            return "سدد كامل المديونية بخصم" if disc else "سدد كامل المديونية"
        if key.startswith("جدوله"):
            return "جدولة"
        return None

    def _errors_for_row(sub, pay, net):
        errs = []
        matched = _match_payment_state(sub)
        is_pay_state = matched is not None
        if matched in MUST_POSITIVE and pay == 0:
            errs.append("Payment صفر مع حالة سداد")
        if matched == "مسدد مسبقًا" and pay == 0:
            errs.append("Payment صفر مع حالة مسدد مسبقًا")
        if not is_pay_state and pay > 0:
            errs.append("Payment > 0 بدون حالة سداد")
        if matched == "سدد كامل المديونية" and net >= 50:
            errs.append("متبقي بعد سداد كامل")
        elif matched == "جدولة مقفلة" and net >= 50:
            errs.append("متبقي مع جدولة مقفلة")
        elif matched == "جدولة مقفلة بخصم" and net == 0:
            errs.append("Net Amount صفر مع جدولة مقفلة بخصم")
        elif matched == "سدد كامل المديونية بخصم" and net == 0:
            errs.append("Net Amount صفر مع سداد بخصم")
        # جدولة عادية + متبقي / سداد بخصم + Payment و Net فيهم رقم → طبيعي مش خطأ
        return errs

    def _detect_errors_df(df, sub_col, pay_col, net_col):
        rows = []
        for _, row in df.iterrows():
            sub = str(row[sub_col]).strip() if pd.notna(row[sub_col]) else ""
            pay = _num(row[pay_col]) if pay_col else 0.0
            net = _num(row[net_col]) if net_col else 0.0
            errs = _errors_for_row(sub, pay, net)
            if errs:
                rec = row.to_dict()
                rec["سبب_الخطأ"] = " | ".join(errs)
                rows.append(rec)
        return pd.DataFrame(rows)

    # ---------- فحص أول مرة ----------
    if st.session_state["case_mode"] == "scan":
        st.caption("ارفع المحفظة ← كشف تعارض Sub State مع Payment / Net Amount")
        up = st.file_uploader("ملف المحفظة", type=["xlsx", "xls", "csv"], key="case_file")
        if up and run_button("فحص أخطاء الحالات", up, "btn_case_scan"):
            df, _ = _ops_read_excel(up)
            sub_col = _ops_find_col(df, SUB_CANDS)
            pay_col = _ops_find_col(df, PAY_CANDS)
            net_col = _ops_find_col(df, NET_CANDS)
            if not sub_col:
                st.error("محتاج عمود Sub State")
                st.stop()
            if not pay_col or not net_col:
                st.error("محتاج عمود Payment وعمود Net Amount عشان الفحص يكون دقيق")
                st.write("الأعمدة الموجودة:", list(df.columns))
                st.stop()
            df, _who = collector_filter(df, "flt_case")
            err_df = _detect_errors_df(df, sub_col, pay_col, net_col)
            kpi_row([dict(label="عدد الأخطاء", value=f"{len(err_df):,}", sub=f"<b>{rpct(len(err_df), len(df))}%</b> من الملف", color=BAD)])
            with st.expander("تصنيف الحالات الموجودة في الملف"):
                d = df[sub_col].astype(str).str.strip().value_counts().reset_index()
                d.columns = ["Sub State", "العدد"]
                d["التصنيف"] = d["Sub State"].map(lambda v: _match_payment_state(v) or "غير معروف (عادي)")
                d["النص الخام"] = d["Sub State"].map(repr)
                df_show(d)
                if len(err_df):
                    st.write("أسباب الأخطاء:")
                    df_show(err_df["سبب_الخطأ"].value_counts().reset_index())
            if len(err_df):
                df_show(err_df)
                _ops_to_excel_download(
                    {"أخطاء الحالات": err_df},
                    f"EJADA_case_errors_{datetime.today().strftime('%Y-%m-%d')}.xlsx",
                )
            else:
                st.success("لا توجد أخطاء ظاهرة بالقواعد الحالية")

    # ---------- متابعة ----------
    else:
        st.caption(
            "تقرير أخطاء قديم + محفظة جديدة ← الحالة الفرعية الجديدة جنب القديمة | "
            "تم تغير الحالة / لم يتم تغيير الحالة | + أخطاء جديدة"
        )
        c1, c2 = st.columns(2)
        with c1:
            old_f = st.file_uploader("شيت أخطاء الحالات السابق", type=["xlsx", "xls", "csv"], key="case_old")
        with c2:
            new_f = st.file_uploader("المحفظة الجديدة", type=["xlsx", "xls", "csv"], key="case_new")

        if old_f and new_f and run_button("بدء متابعة أخطاء الحالات", [old_f, new_f], "btn_case_follow"):
            df_old, _ = _ops_read_excel(old_f)
            df_new, _ = _ops_read_excel(new_f)

            acc_old = _ops_find_col(df_old, ACC_CANDS)
            acc_new = _ops_find_col(df_new, ACC_CANDS)
            sub_old = _ops_find_col(df_old, SUB_CANDS)
            sub_new = _ops_find_col(df_new, SUB_CANDS)
            pay_new = _ops_find_col(df_new, PAY_CANDS)
            net_new = _ops_find_col(df_new, NET_CANDS)

            if not acc_old or not acc_new:
                st.error("محتاج عمود رقم الحساب/المطالبة في التقرير القديم والمحفظة الجديدة")
                st.write("التقرير القديم:", list(df_old.columns))
                st.write("المحفظة:", list(df_new.columns))
                st.stop()
            if not sub_new:
                st.error("محتاج عمود Sub State في المحفظة الجديدة")
                st.stop()
            if not pay_new or not net_new:
                st.error("محتاج عمود Payment وعمود Net Amount في المحفظة الجديدة")
                st.write("المحفظة:", list(df_new.columns))
                st.stop()

            def _row_still_error(row):
                """هل الصف لسه فيه خطأ حسب قواعد الفحص؟"""
                sub = str(row[sub_new]).strip() if pd.notna(row[sub_new]) else ""
                pay = _num(row[pay_new]) if pay_new else 0.0
                net = _num(row[net_new]) if net_new else 0.0
                return bool(_errors_for_row(sub, pay, net))

            # خريطة المحفظة الجديدة: حساب → الصف
            new_by_acc = {}
            for _, row in df_new.iterrows():
                k = _norm_id(row[acc_new])
                if k:
                    new_by_acc[k] = row

            # كل أخطاء المحفظة الجديدة (للأخطاء الجديدة)
            current_err = _detect_errors_df(df_new, sub_new, pay_new, net_new)

            follow_rows = []
            old_keys = set()

            for _, row in df_old.iterrows():
                k = _norm_id(row[acc_old])
                if not k:
                    continue
                old_keys.add(k)
                rec = row.to_dict()
                old_sub = ""
                if sub_old and sub_old in row.index and pd.notna(row[sub_old]):
                    old_sub = str(row[sub_old]).strip()
                # لو مفيش عمود sub في القديم، جرّب اسم شائع
                if not old_sub:
                    for alt in ("Sub State", "SubState", "الحالة الفرعية"):
                        if alt in row.index and pd.notna(row[alt]):
                            old_sub = str(row[alt]).strip()
                            break

                if k not in new_by_acc:
                    rec["الحالة الفرعية الجديدة"] = ""
                    rec["حالة_المتابعة"] = "غير موجود في المحفظة الجديدة"
                    follow_rows.append(rec)
                    continue

                new_row = new_by_acc[k]
                new_sub = str(new_row[sub_new]).strip() if pd.notna(new_row[sub_new]) else ""
                rec["الحالة الفرعية الجديدة"] = new_sub

                still_err = _row_still_error(new_row)
                # اتغيرت وبقت صح = الحالة الجديدة مش خطأ
                if not still_err:
                    rec["حالة_المتابعة"] = "تم تغير الحالة"
                    rec["سبب_الخطأ"] = ""  # امسح سبب الخطأ القديم
                else:
                    rec["حالة_المتابعة"] = "لم يتم تغيير الحالة"
                    pay = _num(new_row[pay_new]) if pay_new else 0.0
                    net = _num(new_row[net_new]) if net_new else 0.0
                    errs_now = _errors_for_row(new_sub, pay, net)
                    if errs_now:
                        rec["سبب_الخطأ"] = " | ".join(errs_now)
                follow_rows.append(rec)

            follow_df = pd.DataFrame(follow_rows)

            # أخطاء جديدة: في المحفظة ومش في التقرير القديم
            new_only_rows = []
            if len(current_err):
                for _, row in current_err.iterrows():
                    k = _norm_id(row[acc_new])
                    if k and k not in old_keys:
                        rec = row.to_dict()
                        rec["الحالة الفرعية الجديدة"] = str(row[sub_new]).strip() if sub_new in row.index and pd.notna(row[sub_new]) else ""
                        rec["حالة_المتابعة"] = "خطأ جديد"
                        new_only_rows.append(rec)
            new_only_df = pd.DataFrame(new_only_rows)

            # الفلتر بعد المطابقة عشان مقارنة القديم بالجديد تفضل على الملف كله
            _, _who = collector_filter(df_new, "flt_case_follow")
            follow_df = filter_by_collector(follow_df, _who)
            new_only_df = filter_by_collector(new_only_df, _who)

            combined = pd.concat([follow_df, new_only_df], ignore_index=True, sort=False)

            # رتّب الأعمدة: Sub State القديمة ثم الحالة الفرعية الجديدة ثم حالة المتابعة
            preferred = []
            if sub_old and sub_old in combined.columns:
                preferred.append(sub_old)
            elif "Sub State" in combined.columns:
                preferred.append("Sub State")
            for col in ("الحالة الفرعية الجديدة", "حالة_المتابعة", "سبب_الخطأ"):
                if col in combined.columns:
                    preferred.append(col)
            rest = [c for c in combined.columns if c not in preferred]
            combined = combined[preferred + rest]

            n_fixed = int((follow_df["حالة_المتابعة"] == "تم تغير الحالة").sum()) if len(follow_df) else 0
            n_same = int((follow_df["حالة_المتابعة"] == "لم يتم تغيير الحالة").sum()) if len(follow_df) else 0
            n_missing = int((follow_df["حالة_المتابعة"] == "غير موجود في المحفظة الجديدة").sum()) if len(follow_df) else 0
            n_new = len(new_only_df)

            kpi_row([dict(label="تم تغير الحالة", value=f"{n_fixed:,}", color=GOOD), dict(label="لم يتم تغيير الحالة", value=f"{n_same:,}", color=BAD),
                     dict(label="أخطاء جديدة", value=f"{n_new:,}", color=WARN), dict(label="غير موجود بالمحفظة", value=f"{n_missing:,}")])

            st.markdown("##### نتيجة المتابعة")
            df_show(combined)

            sheets = {"متابعة أخطاء الحالات": combined}
            if len(follow_df):
                sheets["الحالات القديمة"] = follow_df
            if len(new_only_df):
                sheets["أخطاء جديدة"] = new_only_df
            _ops_to_excel_download(
                sheets,
                f"EJADA_case_errors_followup_{datetime.today().strftime('%Y-%m-%d')}.xlsx",
            )

# ============================================================
# ⑧ التوزيع
# ============================================================
elif mode.startswith("⑧"):
    up = st.file_uploader("ملف المحفظة", type=["xlsx", "xls"], key="dist_file")
    SALES_CANDS = ["Sales Person", "SalesPerson", "Collector", "المحصل", "المحصّل", "Create By"]
    SUB_CANDS = ["Sub State", "SubState", "الحالة الفرعية"]
    NET_CANDS = ["Net Amount", "NetAmount", "صافي المبلغ"]
    if up and run_button("تحليل التوزيع", up, "btn_dist"):
        df, _ = _ops_read_excel(up)
        sales_col = _ops_find_col(df, SALES_CANDS)
        sub_col = _ops_find_col(df, SUB_CANDS)
        net_col = _ops_find_col(df, NET_CANDS)
        if not sales_col:
            st.error("محتاج عمود المحصل")
            st.write(list(df.columns))
            st.stop()
        df, _who = collector_filter(df, "flt_dist", sales_col)
        dist = df.groupby(sales_col).size().reset_index(name="عدد الحالات")
        if net_col:
            amounts = pd.to_numeric(df[net_col], errors="coerce").fillna(0)
            amt = df.assign(_a=amounts).groupby(sales_col)["_a"].sum().reset_index(name="إجمالي المديونية")
            dist = dist.merge(amt, on=sales_col, how="left")
        if sub_col:
            pivot = pd.crosstab(df[sales_col], df[sub_col].astype(str).str.strip())
            dist = dist.merge(pivot.reset_index(), on=sales_col, how="left")
        dist = dist.sort_values("عدد الحالات", ascending=False)
        kpi_row([dict(label="إجمالي الحالات", value=f"{int(dist['عدد الحالات'].sum()):,}"),
                 dict(label="عدد المحصلين", value=f"{len(dist):,}")])
        df_show(dist)
        with card("عدد الحالات لكل محصل (أعلى 20)"):
            show(hbar(dist, sales_col, "عدد الحالات", PRIMARY, max_rows=20))
        _ops_to_excel_download({"التوزيع": dist}, f"EJADA_distribution_{datetime.today().strftime('%Y-%m-%d')}.xlsx")

# ============================================================
# ⑨ تنظيف أرقام الهواتف
# ============================================================
elif mode.startswith("⑨"):
    phone_page()

# ============================================================
# ⑩ ظبط شيت الإسناد
# ============================================================
elif mode.startswith("⑩"):
    assign_page()

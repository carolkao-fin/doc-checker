"""報告格式與誤植檢查 — Streamlit 主程式。"""
from __future__ import annotations

import io

import pandas as pd
import streamlit as st

from checker.annotate import annotate
from checker.docx_parser import blocks_to_prompt_text, parse_docx
from checker.excel_parser import excel_to_text
from checker.llm import (MODELS, build_user_content, claude_cli_path, count_tokens,
                         run_claude_code_check, run_llm_check, verify_key)
from checker.rules import run_all

st.set_page_config(page_title="報告格式與誤植檢查", page_icon="📝", layout="wide")

SEV_ORDER = {"高": 0, "中": 1, "低": 2}


# ---------- 存取控制（選用）：在 secrets 設定 APP_PASSWORD 才會啟用 ----------
def password_gate() -> bool:
    try:
        pw = st.secrets["APP_PASSWORD"]
    except Exception:
        pw = None
    if not pw or st.session_state.get("gate_ok"):
        return True
    st.title("📝 報告格式與誤植檢查")
    entered = st.text_input("請輸入網站通行碼", type="password")
    if entered:
        if entered == pw:
            st.session_state.gate_ok = True
            st.rerun()
        st.error("通行碼錯誤")
    return False


if not password_gate():
    st.stop()


# ---------- 側邊欄：登入（使用者自己的 Anthropic API 金鑰） ----------
LOCAL = "本機 Claude Code（用訂閱）"
API = "API 金鑰"
has_cli = claude_cli_path() is not None

with st.sidebar:
    st.header("🔑 連線 Claude")
    modes = [LOCAL, API] if has_cli else [API]
    mode = st.radio("連線方式", modes, index=0,
                    help="本機模式只在你自己電腦執行時可用，使用已登入的 Claude Code 訂閱額度，不需 API 金鑰。")
    if not has_cli:
        st.caption("偵測不到 Claude Code。若要用訂閱，請在自己電腦安裝 Claude Code 後於本機執行此網站。")
    if mode == LOCAL:
        st.success("將使用本機 Claude Code 的訂閱帳號")
        st.caption("若尚未登入，請先在終端機執行 `claude` 完成登入。")
    elif st.session_state.get("api_key"):
        st.success("已登入")
        if st.button("登出"):
            for k in ("api_key", "result"):
                st.session_state.pop(k, None)
            st.rerun()
    else:
        key = st.text_input("Anthropic API 金鑰", type="password", placeholder="sk-ant-...")
        st.caption("到 [Claude Console](https://platform.claude.com/settings/keys) 建立金鑰。"
                   "金鑰只存在你這次的瀏覽工作階段，不會寫入伺服器；費用由你的帳號計費。")
        if st.button("登入", type="primary", disabled=not key):
            with st.spinner("驗證中…"):
                err = verify_key(key.strip())
            if err:
                st.error(err)
            else:
                st.session_state.api_key = key.strip()
                st.rerun()

    st.divider()
    st.header("⚙️ 檢查設定")
    use_claude = st.toggle("使用 Claude 深度檢查", value=True,
                           help="關閉時只跑規則檢查（不需登入、不花費用）")
    model_label = st.selectbox("模型", list(MODELS), index=0)
    effort = st.select_slider("檢查深度", options=["low", "medium", "high", "xhigh"], value="high",
                              help="越深越仔細，也越慢、越貴")


# ---------- 主畫面 ----------
st.title("📝 報告格式與誤植檢查")
st.write("上傳 Word 報告與相關附件，檢查格式是否與範例一致，以及內文、表格、Excel 數字是否對得上。"
         "結果會以 **Word 註解** 標在原文上供下載。")

c1, c2, c3 = st.columns(3)
with c1:
    main_doc = st.file_uploader("① 待檢查的 Word（.docx）", type=["docx"])
with c2:
    excels = st.file_uploader("② 附件 Excel／CSV（可多個）", type=["xlsx", "xlsm", "csv"],
                              accept_multiple_files=True)
with c3:
    examples = st.file_uploader("③ 過去範例 Word（可多個）", type=["docx"], accept_multiple_files=True)

extra = st.text_area("自訂檢查重點（選填）",
                     placeholder="例：年份一律用民國年；表號格式為「表3-1」；資料來源置於表格下方、靠左、10號字…",
                     height=90)
st.caption("舊版 .doc / .xls 請先在 Office 另存為 .docx / .xlsx。")

need_login = use_claude and mode == API and not st.session_state.get("api_key")
if need_login:
    st.info("要使用 Claude 深度檢查，請先在左側登入；或關閉「使用 Claude 深度檢查」只跑規則檢查。")

if st.button("開始檢查", type="primary", disabled=main_doc is None or need_login):
    doc_bytes = main_doc.getvalue()
    with st.status("檢查中…", expanded=True) as status:
        st.write("解析 Word 文件…")
        doc, blocks = parse_docx(io.BytesIO(doc_bytes))

        example_blocks, example_texts = [], []
        for f in examples or []:
            _, eb = parse_docx(io.BytesIO(f.getvalue()))
            example_blocks.append(eb)
            example_texts.append(f"### 範例：{f.name}\n" + blocks_to_prompt_text(eb))

        excel_texts = []
        for f in excels or []:
            try:
                excel_texts.append(excel_to_text(io.BytesIO(f.getvalue()), f.name))
            except Exception as e:  # 單一檔案壞掉不要中斷整個檢查
                st.warning(f"無法讀取 {f.name}：{e}")

        st.write("執行規則檢查（圖表編號、引用、資料來源、標點、樣式）…")
        issues = run_all(blocks, example_blocks)

        if use_claude:
            model = MODELS[model_label]
            content = build_user_content(blocks_to_prompt_text(blocks), excel_texts, example_texts, extra)
            try:
                if mode == LOCAL:
                    st.write(f"送交本機 Claude Code 檢查（約 {len(content):,} 字，可能需要數分鐘）…")
                    issues += run_claude_code_check(model, content, effort)
                else:
                    n_tok = count_tokens(st.session_state.api_key, model, content)
                    st.write(f"送交 Claude 檢查（輸入約 {n_tok:,} tokens，可能需要數分鐘）…")
                    if n_tok > 950_000:
                        st.error("檔案總量超過模型上限，請減少範例或分章節檢查。")
                    else:
                        issues += run_llm_check(st.session_state.api_key, model, content, effort)
            except Exception as e:
                st.error(f"Claude 檢查失敗：{e}（下方仍顯示規則檢查結果）")

        st.write("產生標註版 Word…")
        issues.sort(key=lambda i: (SEV_ORDER.get(i.severity, 9), i.location))
        annotated, not_placed = annotate(doc, blocks, issues)
        status.update(label=f"完成，共 {len(issues)} 項", state="complete")

    st.session_state.result = {
        "issues": issues, "annotated": annotated, "not_placed": not_placed,
        "name": main_doc.name.rsplit(".", 1)[0],
    }

# ---------- 結果 ----------
res = st.session_state.get("result")
if res:
    issues = res["issues"]
    st.subheader("檢查結果")
    if not issues:
        st.success("沒有發現問題。")
    else:
        m1, m2, m3 = st.columns(3)
        for col, sev in zip((m1, m2, m3), ("高", "中", "低")):
            col.metric(f"{sev}嚴重度", sum(i.severity == sev for i in issues))

        df = pd.DataFrame([{
            "嚴重度": i.severity, "位置": i.location, "類別": i.category, "來源": i.source,
            "原文片段": i.quote, "問題": i.problem, "建議": i.suggestion, "依據": i.evidence,
        } for i in issues])
        f1, f2 = st.columns(2)
        sev_f = f1.multiselect("篩選嚴重度", ["高", "中", "低"], default=["高", "中", "低"])
        cat_f = f2.multiselect("篩選類別", sorted(df["類別"].unique()), default=sorted(df["類別"].unique()))
        view = df[df["嚴重度"].isin(sev_f) & df["類別"].isin(cat_f)]
        st.dataframe(view, use_container_width=True, hide_index=True,
                     column_config={"問題": st.column_config.TextColumn(width="large"),
                                    "建議": st.column_config.TextColumn(width="medium")})

        d1, d2 = st.columns(2)
        d1.download_button("⬇️ 下載標註版 Word", res["annotated"], file_name=f"{res['name']}_檢查標註.docx",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           type="primary")
        d2.download_button("⬇️ 下載問題清單（CSV）", df.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"{res['name']}_問題清單.csv", mime="text/csv")
        if res["not_placed"]:
            st.caption(f"有 {len(res['not_placed'])} 項無法定位到原文，只列在清單中。")
    st.caption("位置代碼：P = 段落、T = 表格，依文件由上而下編號。Claude 的判斷可能有誤，請以人工確認為準。")

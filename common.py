# -*- coding: utf-8 -*-
"""画面（出荷連絡表を作る／追加の出荷を登録する／請求書と照合／販売大将に取り込む）で共通の部品。"""
import json

import pandas as pd
import streamlit as st

APP_VERSION = "v6.1（送り先の確認・追加の出荷・二重の可能性）"

_MD_SPECIAL = "\\`*_{}[]()#+-.!|<>~"


def md_escape(s):
    """GASから返った文字列（シート名・理由など）をマークダウンとして解釈させない。"""
    return "".join("\\" + ch if ch in _MD_SPECIAL else ch for ch in str(s))


def apply_css():
    """スマホ対応（固定のCSSのみ。外から来た文字列は入れない）
    - 表は横にスクロールさせる（画面幅に押し込むと製品名が1文字ずつ改行され、右の列が切れて見えなくなる）
    - スマホ幅では件数の4つを2列×2段にし、タイトルを小さくする"""
    st.markdown("""<style>
[data-testid="stTable"]{overflow-x:auto !important;-webkit-overflow-scrolling:touch}
[data-testid="stTable"] table{min-width:720px}
@media (max-width:640px){
  h1{font-size:1.5rem !important;line-height:1.4 !important}
  .st-key-metrics [data-testid="stHorizontalBlock"]{flex-wrap:wrap !important;gap:.25rem 1rem !important}
  .st-key-metrics [data-testid="stColumn"]{flex:1 1 calc(50% - 1rem) !important;min-width:calc(50% - 1rem) !important;width:calc(50% - 1rem) !important}
  .st-key-metrics [data-testid="stMetricValue"]{font-size:1.6rem !important}
}
</style>""", unsafe_allow_html=True)


def sheet_link():
    """左のメニューに本番の得意先ごと出荷一覧表へのリンクを出す（どの画面でも）。
    URL は Secrets の ICHIRAN_SHEET_URL に置く（スプレッドシートのIDを公開リポジトリに置かないため）。無ければ何も出さない。
    テスト画面にも本番の一覧表を貼る（2026-11-10 決定）ので、見出しに「本番」と書く。"""
    try:
        url = str(st.secrets["ICHIRAN_SHEET_URL"]).strip()
    except Exception:
        return
    if url.startswith("https://docs.google.com/spreadsheets/"):
        st.sidebar.link_button("得意先ごと出荷一覧表（本番）を開く", url, icon="📒", width="stretch")


def require_password():
    """st.secrets['APP_PASSWORD'] が設定されていれば認証を要求。未設定(ローカル)なら素通り。"""
    try:
        expected = st.secrets["APP_PASSWORD"]
    except Exception:
        return True
    if st.session_state.get("auth_ok"):
        return True
    st.markdown("### 🔒 ログイン")
    pw = st.text_input("パスワード", type="password")
    if st.button("ログイン"):
        if pw == expected:
            st.session_state["auth_ok"] = True
            st.rerun()
        else:
            st.error("パスワードが違います")
    return False


def post_ichiran(payload, timeout=90):
    """得意先ごと出荷一覧表のGASへ送る（合言葉と版はここで足す）。返り値はGASの応答（dict）。
    失敗も dict（ok=False, error=理由）で返し、例外は外に出さない。"""
    import requests
    try:
        url = st.secrets["ICHIRAN_GAS_URL"]
        token = st.secrets["ICHIRAN_GAS_TOKEN"]
    except Exception:
        return {"ok": False, "error": "一覧表の接続先（Secrets の ICHIRAN_GAS_URL / ICHIRAN_GAS_TOKEN）が未設定です。"}
    body = json.dumps(dict(payload, token=token, appVersion=APP_VERSION), ensure_ascii=False)
    try:
        r = requests.post(url, data=body.encode("utf-8"),
                          headers={"Content-Type": "application/json; charset=utf-8"}, timeout=timeout)
    except requests.Timeout:
        return {"ok": False, "timeout": True, "error": "一覧表からの応答が時間内に返りませんでした。"}
    except requests.RequestException as e:
        return {"ok": False, "error": "一覧表に接続できませんでした（%s）。" % type(e).__name__}
    try:
        data = r.json()
    except ValueError:
        return {"ok": False, "error": "一覧表から想定外の応答がありました（HTTP %s）。GASの公開設定（アクセス: 全員）を確認してください。"
                                      % r.status_code}
    if not isinstance(data, dict):
        return {"ok": False, "error": "一覧表から想定外の応答がありました。"}
    return data


@st.cache_data(ttl=1800, show_spinner=False)
def fetch_master():
    """商品マスタ（ロット別単価マスタ）をGAS Web App経由で取得し、単価索引を返す。30分キャッシュ。"""
    import requests
    import engine
    url = st.secrets["MASTER_GAS_URL"]
    token = st.secrets["MASTER_GAS_TOKEN"]
    r = requests.get(url, params={"token": token}, timeout=90)
    r.raise_for_status()
    data = r.json()
    if isinstance(data, dict) and data.get("error"):
        raise RuntimeError("マスタAPIエラー: %s（トークン不一致など）" % data["error"])
    return engine.load_master_from_rows(data["values"])


@st.cache_data(ttl=300, show_spinner=False)
def fetch_dest_rules():
    """一覧表の「送り先の読み替え」の行。5分キャッシュ（先方が足したらすぐ効くように短め）。
    読めなければ RuntimeError（失敗はキャッシュしないので、次の操作でもう一度読む）"""
    res = post_ichiran({"action": "destRules"}, timeout=60)
    if not res.get("ok"):
        raise RuntimeError(res.get("error", "不明なエラー"))
    return res.get("rules", [])


def register_ichiran(rows, files):
    """得意先ごと出荷一覧表のGASへ登録する。返り値はGASの応答（dict）。失敗も dict で返し、例外は外に出さない。"""
    res = post_ichiran({"rows": rows, "files": files})
    if res.get("timeout"):
        res["error"] += "登録できている可能性があります。もう一度押しても二重には入りません。"
    return res


def show_ichiran_result(res, latest=False):
    """一覧表への登録結果を表示。登録できなかったときは必ず赤で出す（黙って欠けないように）。"""
    if not res:
        return
    when = "（直前の分）" if latest else ""
    if res.get("skipped"):
        st.warning("📒 得意先ごと出荷一覧表%sには登録していません（「得意先ごと出荷一覧表にも登録する」のチェックを外したため）。" % when)
        return
    if not res.get("ok"):
        st.error("📒 得意先ごと出荷一覧表%sに登録できませんでした：%s" % (when, md_escape(res.get("error", "不明なエラー"))))
        return
    s = res.get("summary", {})
    det = res.get("details", {})
    st.success("📒 得意先ごと出荷一覧表%sに登録しました：新規 %d 行／登録済みのため飛ばした %d 行"
               % (when, s.get("added", 0), s.get("skipped", 0)))
    c1, c2 = st.columns([4, 1])
    c1.caption("登録先: %s（GAS %s）" % (md_escape(res.get("sheetName", "")), md_escape(res.get("codeVersion", ""))))
    if str(res.get("url", "")).startswith("https://docs.google.com/"):
        c2.link_button("一覧表を開く", res["url"])
    if s.get("destFixed"):
        st.info("📮 登録済みの %d 行の送り先を、今回の送り先に直しました。" % s["destFixed"])
        st.table(pd.DataFrame(det.get("destFixed", [])))
    if det.get("destNotFound"):
        st.warning("🔶 送り先を直す行が一覧表に見つかりませんでした（%d 行）。一覧表で手で直してください。" % len(det["destNotFound"]))
        st.table(pd.DataFrame(det["destNotFound"]))
    if det.get("destSkippedSheets"):
        st.warning("🔶 見出しが変わっているため、送り先を直せなかったシートがあります：%s（見出しを元に戻してから、もう一度生成してください）"
                   % md_escape("、".join(det["destSkippedSheets"])))
    if det.get("destError"):
        st.warning("🔶 行の登録はできましたが、送り先を直すところでエラーが出ました：%s（一覧表で送り先を確かめてください）" % md_escape(det["destError"]))
    if s.get("unassigned"):
        st.warning("🔶 %d 行を「未振り分け」に置きました。一覧表で正しい得意先のシートへ行ごと移してください。" % s["unassigned"])
        st.table(pd.DataFrame(det.get("unassigned", [])))
    if s.get("flagged"):
        st.warning("🔶 %d 行が「数量違いの再登録」です。一覧表の「要確認・メモ」を確かめてください。" % s["flagged"])
        st.table(pd.DataFrame(det.get("flagged", [])))
    if det.get("skipped"):
        with st.expander("登録済みのため飛ばした行（%d 行）" % len(det["skipped"])):
            st.table(pd.DataFrame(det["skipped"]))

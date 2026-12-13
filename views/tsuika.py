# -*- coding: utf-8 -*-
"""画面「追加の出荷を登録する」（app.py から呼ばれる）
出荷連絡表（このツールで作った Excel）の「詳細」に足した追加の出荷を、得意先ごと出荷一覧表に登録する。
比べ方・登録する行の作り方は shosai.py。一覧表の行は action 'sales'、登録は出荷連絡表を作る画面と同じ仕組み。
"""
import hashlib
import importlib
import io

import pandas as pd
import streamlit as st

import common
import engine
import shosai

importlib.reload(engine)  # Streamlit Cloudの旧モジュール残留対策
importlib.reload(shosai)

common.apply_css()
_md = common.md_escape

st.title("➕ 追加の出荷を登録する")
st.caption("出荷連絡表の「詳細」シートに足した追加の出荷を、得意先ごと出荷一覧表に登録します。｜%s" % common.APP_VERSION)

with st.sidebar:
    st.header("使い方")
    st.markdown(
        "1. 追加の出荷を、その日の出荷連絡表（このツールで作った Excel）の **「詳細」シートに行で足す**"
        "（得意先・送り先・製品名・ロット・出荷数・単価。商品CDはわかれば）\n"
        "2. その Excel を **2シートのまま** ここに入れる（複数可）\n"
        "3. 表で「新しく登録」「差の分を登録」の行を確かめて **「一覧表に登録する」**\n\n"
        "- 出荷日は、その出荷連絡表の日付で登録します\n"
        "- 一覧表にもうある行は登録しません（同じ Excel を何度入れても二重には入りません）\n"
        "- 同じ得意先・製品・ロットの行を足したときは、合計と一覧表の差の分を登録します\n"
        "- 詳細から消した行や、数を減らした行は、一覧表を変えません。**取り消しは一覧表で行を消してください**\n"
        "- 追加の出荷は、追加の仮納品書で出荷連絡表を作るか、ここで入れるか、**どちらか一方**で（両方だと数が合わなくなります）"
    )

files = st.file_uploader("出荷連絡表（.xlsx）※複数選択可", type=["xlsx"], accept_multiple_files=True, key="tsuika_files")


@st.cache_data(show_spinner=False, max_entries=30)
def _read(name, data):
    return shosai.read_detail(io.BytesIO(data), name)


if not files:
    st.info("出荷連絡表を入れると、一覧表と比べて、足す行を出します。")
    common.show_ichiran_result(st.session_state.get("tsuika_result"), latest=True)
    st.stop()

details = []
for f in files:
    try:
        details.append(_read(f.name, f.getvalue()))
    except Exception as e:
        st.error("%s を読めませんでした：%s" % (_md(f.name), _md(str(e))))
if not details:
    st.stop()

# 出荷日が1つに決まらない Excel（日付が複数・読めない）は、一覧表に無い行を登録する日を選んでもらう
new_dates = {}
for d in details:
    if len(d["日付"]) == 1:
        continue
    if d["日付"]:
        new_dates[d["ファイル"]] = st.selectbox(
            "「%s」には出荷日が複数あります（%s）。一覧表に無い行を登録する出荷日を選んでください" % (d["ファイル"], "、".join(d["日付"])),
            [""] + d["日付"], key="day_" + d["ファイル"])
    else:
        picked = st.date_input("「%s」の出荷日を読めませんでした。出荷日を選んでください" % d["ファイル"], value=None,
                               format="YYYY/MM/DD", key="day_" + d["ファイル"])
        if picked:
            d["日付"] = [picked.isoformat()]

all_dates = sorted({x for d in details for x in d["日付"]} | {v for v in new_dates.values() if v})
if not all_dates:
    st.stop()

# 一覧表のその期間の行（入れたファイル・期間が同じ間は読み直さない。登録したら読み直す）
sig = (tuple((f.name, f.size) for f in files), tuple(all_dates))
cache = st.session_state.get("tsuika_ichiran")
if not cache or cache["sig"] != sig:
    with st.spinner("一覧表を読んでいます…"):
        res = common.post_ichiran({"action": "sales", "start": all_dates[0], "end": all_dates[-1]}, timeout=120)
    if not res.get("ok"):
        st.error("一覧表を読めませんでした：%s" % _md(res.get("error", "不明なエラー")))
        st.stop()
    # 未振り分けの行も「一覧表にある」と見る（GAS v1.9 から返る。古い GAS なら無い）
    cache = {"sig": sig, "rows": res.get("rows", []) + res.get("unassignedRows", []), "unassigned": res.get("unassigned", 0),
             "unassigned_known": "unassignedRows" in res}
    st.session_state["tsuika_ichiran"] = cache

rows = shosai.compare(details, cache["rows"], new_dates)
common.show_ichiran_result(st.session_state.get("tsuika_result"), latest=True)

count = lambda k: sum(1 for r in rows if r["判定"] == k)
st.markdown("#### 一覧表と比べた結果（%s）" % "、".join(d.replace("-", "/") for d in all_dates))
st.caption("新しく登録 %d ／ 差の分を登録 %d ／ 登録済み %d ／ 確認が要る %d"
           % (count(shosai.NEW), count(shosai.DELTA), count(shosai.SAME),
              sum(count(k) for k in shosai.NOT_REGISTERED)))
if cache["unassigned"]:
    st.caption(("※ 一覧表の「未振り分け」にこの期間の行が %d 行あります（ここでは一覧表にある行として比べています）。"
                "正しい得意先のシートへ移してください。" if cache.get("unassigned_known") else
                "※ 一覧表の「未振り分け」にこの期間の行が %d 行あります。未振り分けの行はここでは「一覧表に無い」に見えますが、"
                "登録のときに二重には入りません。") % cache["unassigned"])


def _qty(v):
    return "" if v is None else engine._num_out(v)


def _view(rs, cols):
    return pd.DataFrame([{
        "登録する": r.get("登録する", False), "判定": r["判定"], "出荷日": r["出荷日"], "得意先": r["得意先"], "製品名": r["製品名"],
        "ロット": r["ロット"], "詳細の数": _qty(r["出荷数"]), "一覧表の数": _qty(r["一覧表の数"]), "登録する数": _qty(r["登録する数"]),
        "単位": r["単位"], "単価": "" if r["単価"] is None else engine._num_out(r["単価"]), "送り先": r["送り先"],
        "一覧表と違う": r.get("違い", ""), "理由": r.get("問題", ""), "ファイル": r["ファイル"],
        "詳細の行": "、".join(str(x) for x in r.get("行", [])),
    } for r in rs], columns=cols)


reg = [r for r in rows if r["判定"] in shosai.REGISTER]
if reg:
    st.markdown("##### 登録する行")
    cols = ["登録する", "判定", "出荷日", "得意先", "製品名", "ロット", "登録する数", "詳細の数", "一覧表の数", "単位", "単価", "送り先", "ファイル", "詳細の行"]
    # 表の目印：入れたファイル・期間と、登録した回数（登録したら表を作り直す）
    ekey = "tsuika_editor_" + hashlib.sha256(repr((sig, st.session_state.get("tsuika_round", 0))).encode("utf-8")).hexdigest()[:16]
    small = {c: st.column_config.TextColumn(c, width="small") for c in ("出荷日", "ロット", "登録する数", "詳細の数", "一覧表の数", "単位", "単価")}
    edited = st.data_editor(_view(reg, cols), key=ekey, hide_index=True, width="stretch",
                            disabled=cols[1:],
                            column_config=dict(small, 登録する=st.column_config.CheckboxColumn("登録する", width="small", help="外すと、この行は登録しません"),
                                               判定=st.column_config.TextColumn("判定", width="small"),
                                               製品名=st.column_config.TextColumn("製品名", width="large")))
    for r, flag in zip(reg, edited["登録する"].tolist()):
        r["登録する"] = bool(flag)
else:
    st.success("一覧表に足す行はありません。")

need = [r for r in rows if r["判定"] in shosai.NOT_REGISTERED]
if need:
    st.warning("🔶 登録しない行があります（%d 行）。「直してください」「出荷日を選んでください」は直してから入れ直してください。"
               "「一覧表の方が多い」「詳細に無い」「一覧表を確かめてください」は、取り消しや数の直しなら **一覧表で行を直すか消してください**"
               "（一覧表は変えていません）。" % len(need))
    st.table(_view(need, ["判定", "出荷日", "得意先", "製品名", "ロット", "詳細の数", "一覧表の数", "理由", "ファイル", "詳細の行"]))

diff = [r for r in rows if r.get("違い")]
if diff:
    st.info("送り先・単価が一覧表と違う行があります（%d 行）。一覧表は変えていません。" % len(diff))
    st.table(_view(diff, ["出荷日", "得意先", "製品名", "ロット", "一覧表と違う", "送り先", "単価", "ファイル"]))

same = [r for r in rows if r["判定"] == shosai.SAME]
if same:
    with st.expander("登録済みの行（%d 行）" % len(same)):
        st.table(_view(same, ["出荷日", "得意先", "製品名", "ロット", "詳細の数", "一覧表の数", "ファイル"]))

n_on = sum(1 for r in reg if r.get("登録する"))
if st.button("📒 一覧表に登録する（%d 行）" % n_on, type="primary", disabled=not n_on):
    master_index = None
    try:
        with st.spinner("商品マスタを取得中…"):
            master_index, _ = common.fetch_master()
    except Exception as e:   # 商品マスタが無くても登録はできる（商品CD・単価を補わないだけ）
        st.warning("商品マスタを読めなかったため、商品CD・単価は詳細に書いてあるままで登録します（%s）" % _md(str(e)))
    send = shosai.to_register(reg, master_index)
    with st.spinner("得意先ごと出荷一覧表に登録中…"):
        res = common.register_ichiran(send, [f.name for f in files])
    st.session_state["tsuika_result"] = res
    st.session_state.pop("tsuika_ichiran", None)   # 登録したあとの一覧表で比べ直す
    st.session_state["tsuika_round"] = st.session_state.get("tsuika_round", 0) + 1
    st.rerun()

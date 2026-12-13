# -*- coding: utf-8 -*-
"""出荷連絡表 自動生成 — 画面「出荷連絡表を作る」（app.py から呼ばれる）
仮納品書 → 送り先の確認（直せる）→ ボタン → 単価入り出荷連絡表をダウンロード＋得意先ごと出荷一覧表に登録。
"""
import hashlib
import importlib
import io

import pandas as pd
import streamlit as st

import common
import engine
import okurijo
importlib.reload(engine)  # Streamlit Cloudの旧モジュール残留対策（app.pyと常に同じ版に揃える）
importlib.reload(okurijo)

_XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

common.apply_css()


def _detail_preview_df(groups):
    """ダウンロードの『詳細シート』と同じ内容（得意先＝シート名／商品CD昇順／CD0補正）。"""
    dated = [(g["日付"], r) for g in groups for r in g["records"]]
    dated = sorted(dated, key=lambda dr: engine._cd_sortkey(dr[1]["商品CD"]))
    rows = [{
        "得意先": r.get("得意先", ""), "送り先": engine.okurisaki(r),
        "製品名": engine.detail_name(r), "ロット": r["ロット"],
        "出荷数": engine._qty_disp(r),
        "単価": ("" if r["単価"] is None else r["単価"]),
        "ケース": engine._cases_str(r["cases"]),
        "商品CD": engine._pad_cd(r["商品CD"]), "試作番号": r["試作番号"],
        "要確認": ("要確認" if r["要確認"] else ""), "メモ": r["メモ"],
    } for dl, r in dated]
    return pd.DataFrame(rows) if rows else pd.DataFrame({"(なし)": []})


_md_escape = common.md_escape


@st.cache_data(show_spinner=False, max_entries=20)
def _tabs_of(blobs):
    """仮納品書（[(ファイル名, bytes)]）→ 送り先の確認の表の元（ファイル×タブごとの宛先・出荷日）"""
    items = []
    for name, data in blobs:
        it, _, _ = engine.parse_karinouhin(io.BytesIO(data))
        for x in it:
            x["ファイル"] = name
        items += it
    return okurijo.tab_list(items)


@st.cache_data(show_spinner=False, max_entries=20)
def _read_seino(blobs):
    return okurijo.read_seino(list(blobs))


def _sig(*parts):
    """入力が変わったら確認の表を作り直すための目印"""
    h = hashlib.sha256()
    for p in parts:
        h.update(repr(p).encode("utf-8"))
    return h.hexdigest()[:16]


def _push_history(filename, data, summary):
    """このセッションの直近3件を保持（新しい順）。サーバーには保存しない。"""
    hist = st.session_state.setdefault("history", [])
    hist.insert(0, {"filename": filename, "data": data, "summary": summary})
    del hist[3:]


APP_VERSION = common.APP_VERSION
st.title("📦 出荷連絡表 自動生成（MVP）")
st.caption(f"仮納品書をアップロードして「生成」を押すと、単価入りの出荷連絡表ができます。単価は商品マスタから自動取得。｜{APP_VERSION}")

with st.sidebar:
    st.header("使い方")
    st.markdown(
        "1. **仮納品書**（Excel）をアップロード（**複数選択可**）\n"
        "2. その日の **西濃の出荷データ**（CSV・鷺洲／西九条）があれば入れる（任意）\n"
        "3. **送り先の確認** の表を見て、違う送り先を直す\n"
        "4. **生成**ボタンを押して **ダウンロード**（単価は商品マスタから自動取得）\n\n"
        "- 送り先は、西濃のデータの届け先 → 一覧表の「送り先の読み替え」→ 仮納品書の宛先 の順で決めます。"
        "表で直すと、出荷連絡表の2シートと一覧表の送り先が全部その値になります（生成のあとに直して、もう一度生成しても一覧表に効きます）\n"
        "- 複数ファイル／複数シートは **出荷日ごとに別シート**で1つのExcelにまとめます\n"
        "- 同一日付の中は製品×ロットで合算します\n"
        "- 資材／残資材は自動で除外、有償サンプルは含めます\n"
        "- **赤文字（黒との二重記載の控え）は自動で除外**し二重計上しません\n"
        "- 同じ製品・ロット・送り先が別のタブにもあると **二重の可能性** として要確認にします\n"
        "- 単価は品名＋数量（ロット閾値）で自動ひも付け。引けない／曖昧な行は **🔶要確認**\n"
        "- 生成すると **得意先ごと出荷一覧表** にも自動で登録（同じ内容は二重に入りません。入れたくないときは生成ボタンの上のチェックを外す）\n"
        "- **追加の出荷** は、出荷連絡表の「詳細」に行を足して、左のメニュー「追加の出荷を登録する」から入れます\n"
        "- 直近3件は画面下の **履歴** から再ダウンロード可（このセッション内のみ）"
    )
    date_label = st.text_input("出荷日（空欄なら仮納品書から自動取得）", value="",
                               help="例: 2026-06-08。空欄のままなら仮納品書の日付を自動で使います。")

kari = st.file_uploader("仮納品書（.xlsx / .xlsm）※複数選択可", type=["xlsx", "xlsm"],
                        accept_multiple_files=True)
st.caption("単価は商品マスタ（ロット別単価マスタ）から自動取得します。マスタのアップロードは不要です。")

seino = st.file_uploader("西濃の出荷データ（CSV）※任意・複数選択可", type=["csv"], key="seino_csv", accept_multiple_files=True,
                         help="運賃請求に使っている「西濃　…(鷺洲).csv」「(西九条).csv」と同じものです。"
                              "入れると、その日の届け先を送り先の初期値にします（仮納品書の宛先と違えば、届け先を使います）。")

# 送り先の確認（2026-12-11 先方: 薬事のチェックの基準は送り状の宛先。画面で1回直せば2シートと一覧表に反映）
dest_override = None
if kari:
    tabs = []
    try:
        tabs = _tabs_of(tuple((f.name, f.getvalue()) for f in kari))
    except Exception as e:
        st.error("仮納品書を読めませんでした：%s" % _md_escape(str(e)))
    shipments = None
    if seino:
        try:
            shipments = _read_seino(tuple((f.name, f.getvalue()) for f in seino))
        except ValueError as e:
            st.error("西濃の出荷データを読めませんでした：%s（送り先は仮納品書の宛先のまま決めます）" % _md_escape(str(e)))
    # 送り先の読み替えは、仮納品書を入れたときに1回読んで、同じ仮納品書の間は変えない（途中で変わると表の手直しが消えるため）
    kari_sig = _sig([(f.name, f.size) for f in kari], date_label)
    saved = st.session_state.get("dest_rules")
    rule_err = ""
    if saved and saved["sig"] == kari_sig:
        rules, rule_err = saved["rules"], saved["err"]
    else:
        try:
            rules = common.fetch_dest_rules()
        except Exception as e:   # 読めなくても送り先の表は作る（仮納品書を入れ直すと、もう一度読む）
            rules, rule_err = [], str(e)
        st.session_state["dest_rules"] = {"sig": kari_sig, "rules": rules, "err": rule_err}
    fixed_date = engine.parse_date(date_label) if date_label.strip() else None
    if fixed_date:   # 出荷日を手で入れたときは、その日の西濃のデータと比べる
        tabs = [dict(t, 出荷日=fixed_date.isoformat()) for t in tabs]
    rows = okurijo.suggest(tabs, shipments, okurijo.parse_rules(rules))
    if rows:
        st.markdown("#### 送り先の確認")
        n_diff = sum(1 for r in rows if okurijo.norm(r["送り先"]) != okurijo.norm(r["仮納品書の宛先"]))
        st.caption("仮納品書のタブごとの送り先です（仮納品書の宛先と違う送り先が %d 件）。違うときは「送り先」を書き換えてください。"
                   "出荷連絡表の2シートと、得意先ごと出荷一覧表の送り先がこの値になります。" % n_diff)
        if rule_err:
            st.warning("一覧表の「送り先の読み替え」を読めませんでした（%s）。読み替え（宛先と届け先がいつも違う先）なしで決めています。"
                       "送り先を確かめてください。" % _md_escape(rule_err))
        if seino and shipments is not None and not any(s["日付"] in {r["出荷日"] for r in rows} for s in shipments):
            st.warning("入れた西濃の出荷データに、仮納品書の日付（%s）の出荷がありません。日付の違うデータではありませんか？"
                       % "、".join(sorted({r["出荷日"] for r in rows if r["出荷日"]})))
        key = "dest_editor_" + _sig([(f.name, f.size) for f in kari], [(f.name, f.size) for f in (seino or [])], date_label)
        edited = st.data_editor(
            pd.DataFrame(rows)[["出荷日", "ファイル", "タブ", "仮納品書の宛先", "送り先", "根拠"]],
            key=key, hide_index=True, width="stretch",
            disabled=["出荷日", "ファイル", "タブ", "仮納品書の宛先", "根拠"],
            column_config={
                "出荷日": st.column_config.TextColumn("出荷日", width="small"),
                "ファイル": st.column_config.TextColumn("ファイル", width="small"),
                "タブ": st.column_config.TextColumn("タブ", width="medium"),
                "仮納品書の宛先": st.column_config.TextColumn("仮納品書の宛先", width="medium"),
                "送り先": st.column_config.TextColumn("送り先（使う値・直せる）", width="medium", help="出荷連絡表の2シートと一覧表に載せる送り先"),
                "根拠": st.column_config.TextColumn("根拠", width="medium", help="送り先をどこから決めたか"),
            })
        # この表で一度でも直したタブ（直したあと宛先に戻したときも、一覧表の送り先を戻すため）
        touched = st.session_state.setdefault("touched_" + key, set())
        for r, ed in zip(rows, edited["送り先"].tolist()):
            if okurijo.norm(ed or "") != okurijo.norm(r["送り先"]):
                touched.add((r["ファイル"], r["タブ"]))
        dest_override = okurijo.to_override(rows, edited["送り先"].tolist(), touched)

# 一覧表への登録は初期値オン（付け忘れが請求漏れの元になるため）。昔の日付の印刷し直しなど、入れたくないときだけ外す
register_ichiran = st.checkbox(
    "得意先ごと出荷一覧表にも登録する", value=True, key="register_ichiran",
    help="昔の日付の出荷連絡表を印刷し直すときなど、一覧表に入れたくないときだけ外してください。"
         "チェックを入れたまま同じ仮納品書で2回生成しても、同じ内容は二重には入りません。")
go = st.button("🚀 出荷連絡表を生成", type="primary", disabled=not kari)

if go and kari:
    try:
        with st.spinner("商品マスタを取得中…"):
            master_index, master_count = common.fetch_master()
    except Exception as e:
        st.error(f"商品マスタの取得に失敗しました（Secrets の MASTER_GAS_URL / MASTER_GAS_TOKEN をご確認ください）: {e}")
        st.stop()
    try:
        with st.spinner("解析中…"):
            groups, stats, debug = engine.generate(kari, master_index, master_count, date_label, dest_override=dest_override)
    except Exception as e:
        st.error(f"処理でエラーが発生しました: {e}")
        st.stop()

    dates = stats["日付一覧"]
    with st.container(key="metrics"):  # key はスマホ用CSSの目印（.st-key-metrics）
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("製品数", stats["出荷連絡表 行数"])
        m2.metric("要確認 製品数", stats["要確認 行数"])
        m3.metric("出荷日(シート)数", stats["シート数"])
        m4.metric("仮納品書ファイル数", stats["ファイル数"])

    _src = "仮納品書から自動取得" if stats.get("日付自動取得") else ("手入力" if date_label.strip() else "本日")
    st.caption(f"📅 出荷日: **{' / '.join(dates)}**（{_src}）／ マスタ商品数 {stats['マスタ商品数']}")
    if len(dates) > 1:
        st.info(f"🗂 複数の出荷日（{', '.join(dates)}）を検出 → **日付ごとに別シート**で1つのExcelにまとめました。")

    if stats["要確認 行数"]:
        st.warning(f"🔶 {stats['要確認 行数']} 行が「要確認」です（単価未取得・数量帯外・名前衝突・二重の可能性など）。下表の該当行をご確認ください。")
    else:
        st.success("✅ すべての行で単価をひも付けできました。")
    if stats.get("二重の可能性"):
        st.warning("🔶 二重の可能性：同じ製品・ロット・送り先が、別のタブにもあります（%d 行）。仮納品書を作り替えたときの消し忘れでないか確かめてください。"
                   "行は消していません。" % len(stats["二重の可能性"]))
        st.table(pd.DataFrame(stats["二重の可能性"]))

    # ダウンロード（日付ごとのシートを持つ1ブック）
    bio = engine.to_workbook(groups)
    fname = f"出荷連絡表_{dates[0]}.xlsx" if len(dates) == 1 else f"出荷連絡表_{dates[0]}〜{dates[-1]}.xlsx"
    # on_click="ignore": ダウンロードで画面を作り直さない（下の一覧表への登録を途中で止めないため）
    st.download_button("⬇️ 出荷連絡表をダウンロード", data=bio.getvalue(), file_name=fname,
                       mime=_XLSX_MIME, type="primary", on_click="ignore")
    summary = f"{len(dates)}シート / {stats['出荷連絡表 行数']}行 / 要確認{stats['要確認 行数']}"
    _push_history(fname, bio.getvalue(), summary)

    # 得意先ごと出荷一覧表への登録。出荷連絡表の作成とは独立させ、失敗しても上のダウンロードはそのまま使える
    try:
        ich_rows, ich_problem = engine.ichiran_rows(groups, debug["items"], date_label)
        if not register_ichiran:
            ich_res = {"ok": False, "skipped": True}
        elif ich_problem:
            ich_res = {"ok": False, "error": ich_problem}
        else:
            with st.spinner("得意先ごと出荷一覧表に登録中…"):
                ich_res = common.register_ichiran(ich_rows, [getattr(f, "name", "") for f in kari])
    except Exception as e:  # 一覧表側の不具合で出荷連絡表の画面まで止めない
        ich_res = {"ok": False, "error": "登録の準備中に想定外のエラーが起きました（%s）。" % type(e).__name__}
    st.session_state["ichiran_result"] = ich_res
    common.show_ichiran_result(ich_res)

    # プレビュー＝ダウンロードの「詳細シート」と同じ内容。印刷用シートはダウンロードにのみ入る。
    st.markdown("#### 内容プレビュー（＝詳細シートと同じ。ダウンロードには別途『印刷用シート（実物フォーマット）』も入ります）")
    st.caption("出荷日: " + "、".join(f"{d}（{engine._weekday_jp(d)}）" for d in dates)
               + "　※スマホでは表を横にスクロールできます")
    st.table(_detail_preview_df(groups).style.hide(axis="index"))

    with st.expander(f"🔍 解析の内訳（読めた明細 {len(debug['items'])} 件 / 除外 {len(debug['excluded'])} 件）— 「商品が乗らない」原因の確認用"):
        if debug.get("per_file"):
            st.markdown("**ファイル別の読み取り結果**")
            st.table(pd.DataFrame(debug["per_file"]))
        st.markdown("**① 仮納品書から読み込んだ明細（資材除外後）** — ここに無い商品は仮納品書の読み取りで拾えていません")
        st.table(pd.DataFrame(debug["items"]) if debug["items"] else pd.DataFrame({"(なし)": []}))
        st.markdown("**② 除外した行（資材／残資材・赤文字の控え・応急処置タブの写し）** — ※数量なしは除外せず、上の出荷連絡表に「要確認」で表示します")
        st.table(pd.DataFrame(debug["excluded"]) if debug["excluded"] else pd.DataFrame({"(なし)": []}))
else:
    if not kari:
        st.info("仮納品書をアップロードすると「生成」できます（単価は商品マスタから自動取得）。")
    common.show_ichiran_result(st.session_state.get("ichiran_result"), latest=True)

# ===== 履歴（このセッションの直近3件・サーバー保存なし）=====
_hist = st.session_state.get("history", [])
if _hist:
    st.divider()
    st.markdown("### 🕘 履歴（このセッションの直近3件）")
    st.caption("※サーバーには保存されません。ブラウザを閉じる／アプリ再起動で消えます。")
    for i, h in enumerate(_hist):
        col1, col2 = st.columns([3, 1])
        col1.write(f"**{h['filename']}** — {h['summary']}")
        col2.download_button("⬇️ DL", data=h["data"], file_name=h["filename"],
                             mime=_XLSX_MIME, key=f"hist_{i}")

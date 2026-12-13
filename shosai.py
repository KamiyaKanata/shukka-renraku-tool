# -*- coding: utf-8 -*-
"""出荷連絡表（このツールで作った Excel）の「詳細」シートを読み、得意先ごと一覧表と比べて、足す行を作る。
画面「追加の出荷を登録する」（views/tsuika.py）から使う。

2026-12-11 先方（経理）: 追加の出荷（当日の夕方や翌日以降に連絡が来る。送り状PDFが無いものが多い）は、
作った出荷連絡表の「詳細」シートに行を足して管理している。2シートのままの Excel を読み込ませ、
出荷日はその出荷連絡表の日付で登録してほしい（出荷の日付で売上を計上するため）。

比べ方（出荷日・得意先＝仮納品書のタブ・製品名・ロットが同じものを同じ出荷と見る。一覧表の登録キーと同じ単位）
- 一覧表に無い → 新しく登録
- 詳細の方が多い → 差の分を登録（登録キーに詳細の合計を付けるので、同じ Excel を何度入れても二重にならない）
- 同じ → 登録済み（送り先・単価が一覧表と違えば、見せるだけ）
- 詳細の方が少ない／詳細から消えた → 登録しない（取り消しは一覧表で直してもらう）
"""
import datetime
import re
import unicodedata

from openpyxl import load_workbook

import engine

# 詳細シートの列（engine.DETAIL_COLS）。見出しの名前で探す（列の位置を決め打ちしない）
NEED_COLS = ("得意先", "製品名", "出荷数")
OPT_COLS = ("送り先", "ロット", "単価", "ケース", "商品CD", "試作番号", "要確認", "メモ")

NEW, DELTA, SAME, LESS, GONE, PICK, BAD, CHECK = ("新しく登録", "差の分を登録", "登録済み", "一覧表の方が多い", "詳細に無い",
                                                 "出荷日を選んでください", "直してください", "一覧表を確かめてください")
REGISTER = (NEW, DELTA)
NOT_REGISTERED = (BAD, PICK, LESS, GONE, CHECK)   # 登録せず、画面で知らせる


def _nfkc(v):
    return unicodedata.normalize("NFKC", str(v if v is not None else "")).strip()


def _text(v):
    """セルの値を文字に（123.0 → 123）"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = _nfkc(v).replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def product_name(v):
    """詳細の製品名セル → 登録に使う製品名。バルクは2行目に「○○へバルク出荷」が付き「バルク」が落ちているので戻す"""
    lines = [l.strip() for l in str(v or "").splitlines() if l.strip()]
    if not lines:
        return ""
    if len(lines) >= 2 and lines[-1].endswith("バルク出荷"):
        main = " ".join(lines[:-1])
        return main if "バルク" in main else main + " バルク"
    return " ".join(lines)


def gram_qty(n):
    """原料販売など「20g」と書かれた出荷数の扱い。暫定でA案（数量20・単位 g）。
    販売大将の売上伝票で数量1になっているなら（B案）、ここを (1, "") にする（12/14 先方に確認中）"""
    return n, "g"


def parse_qty(v, name):
    """出荷数のセル → (数量, 単位, 問題の文)。「47kg」→ (47, kg)、「20g」→ gram_qty、数字 → そのまま"""
    bulk = "バルク" in str(name or "")
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, ("kg" if bulk else ""), ""
    if isinstance(v, (int, float)):
        return float(v), ("kg" if bulk else ""), ""
    s = _nfkc(v).lower().replace(",", "").replace(" ", "")
    m = re.fullmatch(r"(\d+(?:\.\d+)?)(kg|g|個|本|ml|l|c/s|cs)?", s)
    if not m:
        return None, "", "出荷数「%s」を数として読めません" % _text(v)
    n, unit = float(m.group(1)), m.group(2) or ""
    if unit == "kg" or bulk:
        return n, "kg", ""
    if unit == "g":
        return gram_qty(n) + ("",)
    return n, "", ""


def _find_sheet(wb):
    for ws in wb.worksheets:
        if _nfkc(ws.title).startswith("詳細"):
            return ws
    for ws in wb.worksheets:
        if "詳細" in _nfkc(ws.cell(1, 1).value):
            return ws
    return None


def _dates_in(text):
    out = []
    for y, m, d in re.findall(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", _nfkc(text)):
        try:
            iso = "%04d-%02d-%02d" % (int(y), int(m), int(d))
            datetime.date.fromisoformat(iso)
        except ValueError:
            continue
        if iso not in out:
            out.append(iso)
    return out


def read_detail(fileobj, name=""):
    """出荷連絡表の Excel → {"ファイル", "日付": [YYYY-MM-DD], "rows": [...]}。
    rows の各行: 得意先・送り先・製品名・ロット・出荷数・単位・単価・ケース・商品CD・試作番号・メモ・行（Excelの行番号）・問題。
    詳細シートや見出しが無いときは ValueError"""
    wb = load_workbook(fileobj, data_only=True)
    ws = _find_sheet(wb)
    if ws is None:
        raise ValueError("%s: 「詳細」シートがありません（このツールで作った出荷連絡表を入れてください）" % name)
    rows = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    hidx, col = None, {}
    for i, r in enumerate(rows[:10]):
        hdr = [_nfkc(c) for c in r]
        if all(k in hdr for k in NEED_COLS):
            hidx = i
            col = {k: hdr.index(k) for k in NEED_COLS + OPT_COLS if k in hdr}
            break
    if hidx is None:
        raise ValueError("%s: 詳細シートに見出し（%s）がありません" % (name, "・".join(NEED_COLS)))
    dates = []
    for r in rows[:hidx]:
        for c in r:
            if "出荷日" in _nfkc(c):
                dates += [d for d in _dates_in(c) if d not in dates]
    if not dates:   # 見出しの上に出荷日が無ければ、印刷シートの名前（2026-12-03）から
        for w in wb.worksheets:
            dates += [d for d in _dates_in(w.title) if d not in dates]
    get = lambda r, k: r[col[k]] if k in col and col[k] < len(r) else None
    out = []
    for i, r in enumerate(rows[hidx + 1:], start=hidx + 2):
        pname = product_name(get(r, "製品名"))
        if not pname:
            continue
        qty, unit, prob = parse_qty(get(r, "出荷数"), pname)
        tab = _text(get(r, "得意先"))
        if not tab:
            prob = "得意先が空です（仮納品書のタブ名か得意先名を入れてください）"
        memo = " / ".join(x for x in (_text(get(r, "要確認")) if _text(get(r, "要確認")) != "要確認" else "", _text(get(r, "メモ"))) if x)
        out.append({"得意先": tab, "送り先": _text(get(r, "送り先")), "製品名": pname, "ロット": _text(get(r, "ロット")),
                    "出荷数": qty, "単位": unit, "単価": _num(get(r, "単価")), "ケース": _text(get(r, "ケース")),
                    "商品CD": engine._pad_cd(_text(get(r, "商品CD"))), "試作番号": _text(get(r, "試作番号")),
                    "メモ": memo, "行": [i], "問題": prob})
    return {"ファイル": name, "日付": dates, "rows": out}


def _key(tab, pname, lot):
    return (str(tab or "").strip(), engine.normalize(pname), str(lot or "").strip())


def merge_rows(rows):
    """同じ得意先・製品・ロットの行を1つにまとめ、数量を足す（元の行と、追加で足した行が同じ品のとき）"""
    out = {}
    for r in rows:
        k = _key(r["得意先"], r["製品名"], r["ロット"])
        if k not in out:
            out[k] = dict(r, 行=list(r["行"]))
            continue
        m = out[k]
        m["出荷数"] = None if (m["出荷数"] is None or r["出荷数"] is None) else m["出荷数"] + r["出荷数"]
        m["行"] += r["行"]
        m["問題"] = m["問題"] or r["問題"]
        for f in ("送り先", "単価", "ケース", "商品CD", "試作番号"):
            if m.get(f) in (None, "") and r.get(f) not in (None, ""):
                m[f] = r[f]
        if r["メモ"] and r["メモ"] not in m["メモ"]:
            m["メモ"] = " / ".join(x for x in (m["メモ"], r["メモ"]) if x)
    return list(out.values())


def index_ichiran(ichiran_rows):
    """一覧表の行（GAS の action 'sales' の rows）→ {(出荷日, タブ, 製品名, ロット): {"数", "送り先", "単価"}}。同じものは足す"""
    idx = {}
    for r in ichiran_rows or []:
        k = (str(r.get("出荷日", "")),) + _key(r.get("仮納品書シート"), r.get("製品名"), _text(r.get("ロット")))
        q = r.get("出荷数")
        q = float(q) if isinstance(q, (int, float)) else None
        e = idx.setdefault(k, {"数": 0.0, "送り先": [], "単価": []})
        e["数"] = None if (e["数"] is None or q is None) else e["数"] + q
        for f in ("送り先", "単価"):
            v = r.get(f)
            if v not in (None, "") and v not in e[f]:
                e[f].append(v)
    return idx


def _same_num(a, b):
    if a is None or b is None:
        return a is None and b is None
    return abs(a - b) < 1e-9


def compare(details, ichiran_rows, new_dates=None):
    """読んだ詳細（read_detail の結果のリスト）と一覧表の行を比べる。
    new_dates: {ファイル名: 出荷日}（出荷日が複数ある Excel で、一覧表に無い行を登録する日）。
    返り値: 画面に出す行のリスト（判定・登録する数つき）"""
    idx = index_ichiran(ichiran_rows)
    out = []
    seen = set()       # 詳細にあった (出荷日, タブ, 製品名, ロット)
    scope = {}         # 詳細にあった (出荷日, タブ) → ファイル名（「詳細に無い」を探す範囲）
    # 1回目: 行ごとの出荷日を決める。同じ出荷が2つのファイルにあると、登録キーが重なって登録全体が止まるか、二重に足されるので見つけておく
    plan, files_of = [], {}
    for d in details:
        dates = d["日付"]
        for r in merge_rows(d["rows"]):
            k = _key(r["得意先"], r["製品名"], r["ロット"])
            for iso in dates:
                scope.setdefault((iso, k[0]), d["ファイル"])
            hits = [iso for iso in dates if (iso,) + k in idx]
            iso = hits[0] if len(hits) == 1 else (dates[0] if len(dates) == 1 else (new_dates or {}).get(d["ファイル"], ""))
            plan.append((d, r, k, iso))
            if iso:
                files_of.setdefault((iso,) + k, []).append(d["ファイル"])
    # 2回目: 一覧表と比べる
    for d, r, k, iso in plan:
        row = dict(r, ファイル=d["ファイル"], 出荷日=iso, 一覧表の数=None, 登録する数=None, 判定="", 違い="")
        ent = idx.get((iso,) + k) if iso else None
        if ent:
            seen.add((iso,) + k)
            row["一覧表の数"] = ent["数"]
        others = [f for f in files_of.get((iso,) + k, []) if f != d["ファイル"]] if iso else []
        if not r["問題"] and others:
            row["問題"] = "同じ出荷日・得意先・製品・ロットの行が、別の出荷連絡表（%s）にもあります。1つのファイルにまとめてから入れてください" % "、".join(others)
        if not row["問題"] and r["出荷数"] is None and not ent:
            row["問題"] = "出荷数が空です"
        if row["問題"]:
            row["判定"] = BAD
        elif not iso:
            row["判定"] = PICK
        elif not ent:
            row["判定"], row["登録する数"] = NEW, r["出荷数"]
        elif ent["数"] is None and r["出荷数"] is not None:
            row["判定"], row["問題"] = CHECK, "一覧表の出荷数が空です（一覧表に数を入れてください）"
        elif _same_num(r["出荷数"], ent["数"]):
            row["判定"] = SAME
        elif r["出荷数"] is not None and ent["数"] is not None and r["出荷数"] > ent["数"]:
            row["判定"], row["登録する数"] = DELTA, round(r["出荷数"] - ent["数"], 6)
        else:
            row["判定"] = LESS
        if ent:
            diffs = []
            if r["送り先"] and ent["送り先"] and all(engine._clean_dest(r["送り先"]) != engine._clean_dest(x) for x in ent["送り先"]):
                diffs.append("送り先（一覧表は %s）" % "／".join(str(x) for x in ent["送り先"]))
            if r["単価"] is not None and ent["単価"] and all(not _same_num(r["単価"], float(x)) for x in ent["単価"] if isinstance(x, (int, float))):
                diffs.append("単価（一覧表は %s）" % "／".join("{:,.0f}".format(x) for x in ent["単価"] if isinstance(x, (int, float))))
            row["違い"] = "、".join(diffs)
        row["登録する"] = row["判定"] in REGISTER
        out.append(row)
    # 一覧表にあって詳細に無い（詳細から消した＝取り消しかもしれない）。入れた Excel にある日付・タブの範囲だけ見る
    # （その日のほかの出荷連絡表の分を「無い」と言わないため）
    for k, ent in idx.items():
        if (k[0], k[1]) in scope and k not in seen:
            out.append({"ファイル": scope[(k[0], k[1])], "出荷日": k[0], "得意先": k[1], "製品名": _name_of(ichiran_rows, k), "ロット": k[3],
                        "出荷数": None, "単位": "", "単価": None, "送り先": "／".join(str(x) for x in ent["送り先"]),
                        "ケース": "", "商品CD": "", "試作番号": "", "メモ": "", "行": [], "問題": "",
                        "一覧表の数": ent["数"], "登録する数": None, "判定": GONE, "違い": "", "登録する": False})
    return out


def _name_of(ichiran_rows, k):
    for r in ichiran_rows or []:
        if (str(r.get("出荷日", "")),) + _key(r.get("仮納品書シート"), r.get("製品名"), _text(r.get("ロット"))) == k:
            return str(r.get("製品名") or "")
    return ""


def _fill_from_master(row, master_index):
    """商品CD・単価が空なら商品マスタから補う（出荷連絡表を作るときと同じ引き方）。補った項目の名前を返す"""
    if not master_index or (row["商品CD"] and row["単価"] is not None):
        return []
    entries = master_index.get(engine.normalize(row["製品名"]), [])
    if not entries:
        entries, _ = engine._fuzzy_master_lookup(row["製品名"], master_index)
    if not entries:
        return []
    chosen, _ = engine.select_price(entries, row["出荷数"] or 0)
    if not chosen or "原料" in (chosen.get("シート") or ""):
        return []
    filled = []
    if not row["商品CD"] and chosen.get("商品CD"):
        row["商品CD"] = engine._pad_cd(chosen["商品CD"])
        filled.append("商品CD")
    if row["単価"] is None and chosen.get("単価") is not None:
        row["単価"] = float(chosen["単価"])
        filled.append("単価")
    if not row["試作番号"] and chosen.get("試作番号"):
        row["試作番号"] = chosen["試作番号"]
    return filled


def to_register(rows, master_index=None):
    """compare の行のうち「登録する」行 → 一覧表の GAS に送る行（engine.ichiran_rows と同じ形）"""
    out = []
    for r in rows:
        if r.get("判定") not in REGISTER or not r.get("登録する"):
            continue
        row = dict(r)
        filled = _fill_from_master(row, master_index)
        nname = engine.normalize(row["製品名"])
        key = "%s|%s|%s|%s" % (row["出荷日"], row["得意先"], nname, row["ロット"])
        notes = []
        if row["判定"] == DELTA:
            key += "|詳細の合計:%s" % engine._num_out(row["出荷数"])
            notes.append("追加の出荷（詳細の合計 %s・それまでの一覧表 %s）" % (engine._num_out(row["出荷数"]), engine._num_out(row["一覧表の数"])))
        else:
            notes.append("出荷連絡表の詳細から登録")
        if filled:
            notes.append("%sは商品マスタから" % "・".join(filled))
        if row.get("メモ"):
            notes.append(row["メモ"])
        q = row["登録する数"]
        out.append({
            "key": key, "出荷日": row["出荷日"], "タブ": row["得意先"], "製品名": row["製品名"], "ロット": row["ロット"],
            "出荷数": None if q is None else engine._num_out(q), "単位": row["単位"],
            "単価": None if row["単価"] is None else engine._num_out(row["単価"]),
            "ケース": row["ケース"], "宛先": engine._clean_dest(row["送り先"]), "送り先": row["送り先"],
            "商品CD": row["商品CD"], "試作番号": row["試作番号"], "要確認": " / ".join(notes), "送り先を直す": False,
        })
    return out

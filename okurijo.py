# -*- coding: utf-8 -*-
"""送り先の決め方。仮納品書のタブごとに、送り先の初期値を決める（画面の「送り先の確認」の表で直せる）。

2026-12-11 先方: 薬事のチェックの基準は送り状の宛先。送り状PDFの読み取りは「読めない」「読み間違い」が多く
（11/27〜12/11 で送り先を変えた21件のうち17件が誤り）、やめた。代わりに、総務の方が運賃請求のために出している
西濃の出荷データ（CSV）の「お届け先」を使う。
2026-12-13 に 8/21〜10/6 の仮納品書177タブで確かめた: 仮納品書の日付は西濃の「出荷予定日」と合う（162件。印刷日は59件）。
宛先が届け先にあるもの162、荷送人から届け先が1つに決まるもの8（得意先の倉庫あての出荷）、間違いは0。

決め方（上が優先）
1. 西濃のデータで、その日の届け先に仮納品書の宛先がある → 宛先のまま
   無ければ、荷送人が宛先かタブ名の出荷を探し、届け先が1つに決まればそれ（例 荷送人＝得意先 → 届け先＝その倉庫）
2. 一覧表の「送り先の読み替え」（仮納品書の宛先 → いつもの届け先。先方が足せる）
3. どれでもなければ仮納品書の宛先
"""
import csv
import difflib
import io
import re
import unicodedata

import engine

SAME_MIN = 0.80         # 宛先と届け先を「同じ」と見る一致率の下限

_CORP = re.compile(r"株式会社|有限会社|合同会社|合資会社|\(株\)|\(有\)|㈱|㈲")


def norm(s):
    """比べる用: 全角半角・空白・記号・法人格・敬称をそろえる"""
    s = unicodedata.normalize("NFKC", str(s or ""))
    s = _CORP.sub("", s)
    s = re.sub(r"[\s・･.\-ー—―_|\"'`\[\]{}#¢]", "", s)
    s = re.sub(r"(御中|様)$", "", s)
    return s.upper()


def ratio(a, b):
    """2つの名前の近さ（0〜1）。片方がもう片方に含まれていれば、長さの差を少しだけ割り引く"""
    x, y = norm(a), norm(b)
    if not x or not y:
        return 0.0
    if x == y:
        return 1.0
    r = difflib.SequenceMatcher(None, x, y).ratio()
    short, long_ = sorted((x, y), key=len)
    if len(short) >= 3 and short in long_:
        r = max(r, 0.85)
    return r


# ===================== 西濃の出荷データ（CSV） =====================
# 西濃のシステムから出したもの。cp932・45列。11月分は見出しあり、10月分は見出しなし（列の並びは同じ）。
# 見出しがあれば名前で列を探し、無ければこの位置で読む
SEINO_COLS = {"出荷予定日": 0, "お問合せ番号": 2, "荷送人名称": 10, "お届け先名称1": 18, "お届け先名称2": 19}
SEINO_WIDTH = 45


def _decode(b):
    for enc in ("cp932", "utf-8-sig"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("文字コードが読めません")


def _nfkc(s):
    return unicodedata.normalize("NFKC", str(s or "")).strip()


def read_seino(files):
    """西濃の出荷データを読む。files: [(ファイル名, bytes)]。
    返り値: [{"日付": "YYYY-MM-DD", "荷送人", "届け先", "送り状番号", "ファイル"}]（送り状番号が同じ行は1つにする）。
    西濃のデータの形でないファイルは ValueError（ファイル名つき）"""
    out, seen = [], set()
    for name, data in files:
        try:
            rows = list(csv.reader(io.StringIO(_decode(data))))
        except (ValueError, csv.Error) as e:
            raise ValueError("%s: 読めません（%s）" % (name, e))
        col, start = dict(SEINO_COLS), 0
        if rows and rows[0] and not re.fullmatch(r"\d{8}", _nfkc(rows[0][0])):
            hdr = [_nfkc(h) for h in rows[0]]
            missing = [k for k in col if k not in hdr]
            if missing:
                raise ValueError("%s: 西濃の出荷データの見出し（%s）がありません。運賃請求に使っている「西濃　…(鷺洲).csv」"
                                 "「(西九条).csv」を入れてください" % (name, "・".join(missing)))
            col = {k: hdr.index(k) for k in col}
            start = 1
        need = max(col.values())
        n = 0
        for r in rows[start:]:
            # 見出しの無いファイルは列の位置で読むので、日付で始まる行は西濃の形（45列・お問合せ番号が数字）かを1行ずつ確かめる
            if not start and r and re.fullmatch(r"\d{8}", _nfkc(r[0])) and (
                    len(r) != SEINO_WIDTH or not re.fullmatch(r"\d{4,}", _nfkc(r[SEINO_COLS["お問合せ番号"]]))):
                raise ValueError("%s: 見出しの無い西濃の出荷データは%d列で、3列目がお問合せ番号のはずです（この形ではないため読みません）"
                                 % (name, SEINO_WIDTH))
            if len(r) <= need:
                continue
            d = _nfkc(r[col["出荷予定日"]])
            if not re.fullmatch(r"\d{8}", d):
                continue
            no = _nfkc(r[col["お問合せ番号"]])
            n += 1
            if no and no in seen:
                continue
            seen.add(no)
            to = " ".join(x for x in (_nfkc(r[col["お届け先名称1"]]), _nfkc(r[col["お届け先名称2"]])) if x)
            out.append({"日付": "%s-%s-%s" % (d[:4], d[4:6], d[6:]), "荷送人": _nfkc(r[col["荷送人名称"]]),
                        "届け先": to, "送り状番号": no, "ファイル": name})
        if not n:
            raise ValueError("%s: 西濃の出荷データとして読める行がありません" % name)
    return out


def tidy_dest(s):
    """西濃の届け先を送り先の表示に（㈱に縮める・「ご担当者様」を外す）"""
    s = re.sub(r"\s*(ご担当者様|ご担当者|ご担当様)\s*$", "", _nfkc(s))
    return engine._disp_dest(s)


# ===================== 送り先の確認の表 =====================
def tab_list(items):
    """仮納品書の明細（engine.parse_karinouhin の結果に「ファイル」を付けたもの）→ (ファイル, タブ) ごとの行"""
    tabs = {}
    for it in items:
        k = (it.get("ファイル", ""), it.get("シート", ""))
        if k not in tabs:
            d = it.get("日付")
            tabs[k] = {"ファイル": k[0], "タブ": k[1], "出荷日": d.isoformat() if d else "",
                       "仮納品書の宛先": engine._disp_dest(it.get("発送先", ""))}
    return list(tabs.values())


def parse_rules(rows):
    """一覧表の「送り先の読み替え」の行（[{"仮納品書の宛先", "送り先", "メモ"}]）→ 使える行だけ（宛先が2文字以上）"""
    out = []
    for r in rows or []:
        key, dest = str(r.get("仮納品書の宛先") or "").strip(), str(r.get("送り先") or "").strip()
        if len(norm(key)) >= 2 and dest:
            out.append({"宛先": key, "送り先": dest, "メモ": str(r.get("メモ") or "").strip()})
    return out


def _rule_for(atena, rules):
    a = norm(atena)
    for r in rules:
        if norm(r["宛先"]) in a:
            return r
    return None


def _tab_base(tab):
    return re.sub(r"\s*[(（]\s*\d+\s*[)）]\s*$", "", str(tab or ""))


def suggest(tabs, shipments=None, rules=None):
    """タブごとの送り先の初期値と根拠を決める。返り値: tabs の各行に「送り先」「根拠」を足したもの"""
    out = []
    for t in tabs:
        atena, dest, why = t["仮納品書の宛先"], t["仮納品書の宛先"], ""
        decided = False
        if shipments:
            day = [s for s in shipments if s["日付"] == t["出荷日"]]
            if not day:
                why = "西濃のデータにこの日の出荷が無い"
            elif any(ratio(atena, s["届け先"]) >= SAME_MIN for s in day):
                why, decided = "西濃のデータと同じ", True
            else:
                base = _tab_base(t["タブ"])
                frm = [s for s in day if ratio(atena, s["荷送人"]) >= SAME_MIN or ratio(base, s["荷送人"]) >= SAME_MIN]
                tos = []
                for s in frm:
                    if norm(s["届け先"]) not in [norm(x["届け先"]) for x in tos]:
                        tos.append(s)
                if len(tos) == 1:
                    dest, why, decided = tidy_dest(tos[0]["届け先"]), "西濃のデータ・荷送人 %s" % engine._disp_dest(tos[0]["荷送人"]), True
                elif tos:
                    why = "西濃のデータでは決まらない（候補：%s）" % "／".join(tidy_dest(s["届け先"]) for s in tos[:4])
                else:
                    why = "西濃のデータに無い"
        if not decided:
            r = _rule_for(atena, rules or [])
            if r:
                dest = r["送り先"]
                why = "送り先の読み替え" + ("・%s" % r["メモ"] if r["メモ"] else "")
        out.append(dict(t, 送り先=dest, 根拠=why))
    return out


def to_override(rows, edited_dests, touched=()):
    """確認の表（suggest の結果）と、画面で直したあとの送り先 → engine.apply_dest_override に渡す形
    {(ファイル, タブ): {"送り先", "メモ"}}。
    仮納品書の宛先から変えたタブと、画面で直したタブ（touched＝この画面で一度でも直した (ファイル, タブ)。
    直したあと宛先に戻した場合も一覧表を戻すため）だけを入れる。入ったタブは、一覧表の登録済みの行の送り先も直す"""
    out = {}
    for r, ed in zip(rows, edited_dests):
        dest = str(ed if ed is not None else "").strip()
        if not dest:
            continue
        atena = r["仮納品書の宛先"]
        by_hand = norm(dest) != norm(r["送り先"])
        if not by_hand and norm(dest) == norm(atena) and (r["ファイル"], r["タブ"]) not in set(touched):
            continue
        why = "画面で直した" if by_hand else (r.get("根拠") or "")
        out[(r["ファイル"], r["タブ"])] = {
            "送り先": dest,
            "メモ": ("仮納品書の宛先：%s（%s）" % (engine._clean_dest(atena), why)) if why else ("仮納品書の宛先：%s" % engine._clean_dest(atena)),
        }
    return out

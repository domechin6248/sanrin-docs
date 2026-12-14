"""テンプレート（.docx）の {{変数}} を差し込んで書類を作る。

テンプレートは Word ファイルそのもので、本文・表・フッターにある {{変数名}} を置き換えます。
土地の表は、1行目を見本にして筆の数だけ行を増やします（テンプレートの行数より少ない場合は空行を残します）。
"""

from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

TEMPLATE_DIR = Path(__file__).parent / "templates"

# 作成する書類（テンプレートのファイル名 → 表示名）
DOCUMENTS = {
    "11_見積書.docx": "見積書（ハザード自動判定ツールの見積から作る）",
    "01_同意書.docx": "同意書（兼お申込み書）",
    "06_物件状況等告知書.docx": "物件状況等告知書（兼 誓約書）",
    "02_見積書送付のご案内.docx": "見積書送付のご案内",
    "07_登記に必要な書類の準備のご案内.docx": "登記に必要な書類の準備のご案内（見積書と一緒に送る）",
    "08_前提登記のご案内.docx": "前提登記のご案内（名義が故人のまま・住所が古い方だけ）",
    "09_同封書類の一覧・ご返送前チェック.docx": "同封書類の一覧・ご返送前チェック（見積書と一緒に送る）",
    "03_不動産引き取り契約書.docx": "不動産引き取り契約書",
    "10_契約書の表紙.docx": "契約書の表紙（ロゴ入り・契約書と一緒に送る）",
    "04_契約書送付のご案内.docx": "契約書送付のご案内",
    "05_請求書.docx": "請求書",
}

# 最初からチェックを入れておく書類（ほかは必要なときに選ぶ）
DEFAULT_SELECTED = {"11_見積書.docx"}

_ROW_RE = re.compile(r"<w:tr[ >].*?</w:tr>", re.S)
_PLACEHOLDER_RE = re.compile(r"\{\{([^{}]+)\}\}")
_PARCEL_KEYS = ("土地所在地", "地番", "地目", "地積", "持分", "固定資産税")
_ITEM_KEYS = ("明細項目", "明細金額")
_RISK_KEYS = ("リスク明細項目", "リスク明細金額")


def _expand_rows(
    xml: str, marker: str, keys: tuple[str, ...], count: int, numbered: bool, drop_if_empty: bool = False
) -> str:
    """見本行（変数名に 1 が付いた行）を、件数に合わせて増やす。"""
    rows = [m for m in _ROW_RE.finditer(xml) if marker in m.group(0)]
    if not rows:
        return xml
    proto = rows[0].group(0)
    total = count if drop_if_empty else max(count, len(rows))
    new_rows = []
    for index in range(1, total + 1):
        row = proto
        for key in keys:
            row = row.replace(f"{{{{{key}1}}}}", f"{{{{{key}{index}}}}}")
        if numbered:
            # 「No.」欄の番号（見本行の 1）を差し替える
            row = re.sub(r"(<w:t(?: [^>]*)?>)1(</w:t>)", rf"\g<1>{index}\g<2>", row, count=1)
        new_rows.append(row)
    start, end = rows[0].start(), rows[-1].end()
    return xml[:start] + "".join(new_rows) + xml[end:]


def _expand_parcel_rows(xml: str, parcel_count: int) -> str:
    """土地の表の行を、筆の数に合わせて増やす。"""
    return _expand_rows(xml, "{{土地所在地", _PARCEL_KEYS, parcel_count, True)


def _fill(xml: str, values: dict[str, str]) -> str:
    def repl(match: re.Match) -> str:
        key = match.group(1).strip()
        return escape(str(values.get(key, "")))

    return _PLACEHOLDER_RE.sub(repl, xml)


def _nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def find_template(template_name: str) -> Path:
    """テンプレートのファイルを探す。

    Mac からアップロードすると「ご」などの濁点が分かれた形（NFD）で保存されることがあるため、
    表記を揃えて比較し、先頭の番号（01_ など）が同じファイルも候補にする。
    """
    exact = TEMPLATE_DIR / template_name
    if exact.exists():
        return exact
    files = [f for f in TEMPLATE_DIR.glob("*.docx")] if TEMPLATE_DIR.exists() else []
    for f in files:
        if _nfc(f.name) == _nfc(template_name):
            return f
    prefix = template_name.split("_", 1)[0] + "_"
    for f in files:
        if f.name.startswith(prefix):
            return f
    found = "、".join(sorted(_nfc(f.name) for f in files)) or "（なし）"
    raise FileNotFoundError(
        f"テンプレート「{template_name}」が templates フォルダに見つかりません。見つかったファイル：{found}"
    )


def render(
    template_name: str, values: dict[str, str], parcel_count: int, item_count: int = 1, risk_count: int = 0
) -> bytes:
    """テンプレートに値を差し込んだ .docx をバイト列で返す。"""
    source = find_template(template_name)
    out = io.BytesIO()
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                xml = data.decode("utf-8")
                if "{{" in xml:
                    xml = _expand_parcel_rows(xml, parcel_count)
                    xml = _expand_rows(xml, "{{明細項目", _ITEM_KEYS, item_count, False)
                    xml = _expand_rows(xml, "{{リスク明細項目", _RISK_KEYS, risk_count, False, drop_if_empty=True)
                    xml = _fill(xml, values)
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    return out.getvalue()


def template_variables() -> dict[str, set[str]]:
    """各テンプレートで使っている変数名（確認用）。"""
    found: dict[str, set[str]] = {}
    for name in DOCUMENTS:
        with zipfile.ZipFile(find_template(name)) as z:
            keys: set[str] = set()
            for item in z.namelist():
                if item.startswith("word/") and item.endswith(".xml"):
                    keys |= set(_PLACEHOLDER_RE.findall(z.read(item).decode("utf-8")))
            found[name] = keys
    return found

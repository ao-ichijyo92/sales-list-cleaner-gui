"""営業リスト クレンジングツール

使い方:
    python clean_list.py                          # raw_companies.csv -> cleaned_sales_list.xlsx
    python clean_list.py 入力.csv 出力.xlsx       # ファイルを指定
入力CSVの必須列: 会社名 / 住所 / 電話番号
"""
import argparse
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

BASE_DIR = Path(__file__).resolve().parent
REQUIRED = ["会社名", "住所", "電話番号"]

PREFECTURES = [
    "北海道", "青森県", "岩手県", "宮城県", "秋田県", "山形県", "福島県", "茨城県", "栃木県", "群馬県",
    "埼玉県", "千葉県", "東京都", "神奈川県", "新潟県", "富山県", "石川県", "福井県", "山梨県", "長野県",
    "岐阜県", "静岡県", "愛知県", "三重県", "滋賀県", "京都府", "大阪府", "兵庫県", "奈良県", "和歌山県",
    "鳥取県", "島根県", "岡山県", "広島県", "山口県", "徳島県", "香川県", "愛媛県", "高知県", "福岡県",
    "佐賀県", "長崎県", "熊本県", "大分県", "宮崎県", "鹿児島県", "沖縄県",
]
CORP_MAP = {"株": "株式会社", "有": "有限会社", "合": "合同会社", "名": "合名会社", "資": "合資会社"}
CORP_NAMES = list(CORP_MAP.values())
DASHES = "ー―‐‑‒–—−－ｰ"  # ハイフン・長音・ダッシュ類


def is_blank(v):
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == ""


def nfkc(s):
    """全角英数・記号・スペースを半角へ。㈱ → (株) などもここで展開される。"""
    return unicodedata.normalize("NFKC", "" if is_blank(s) else str(s)).strip()


def normalize_company(name):
    """法人格を「株式会社」等に統一（前株・後株は元の位置を維持）。"""
    s = nfkc(name)
    s = re.sub(r"\((株|有|合|名|資)\)", lambda m: CORP_MAP[m.group(1)], s)
    s = re.sub(r"\s*(" + "|".join(CORP_NAMES) + r")\s*", r"\1", s)  # 法人格まわりの空白除去
    return re.sub(r"\s+", " ", s).strip()


def normalize_phone(raw):
    """(整形後の電話番号, 備考) を返す。"""
    s = nfkc(raw)
    if not s:
        return "", "電話番号欠損"
    s = re.sub(f"[{DASHES}]", "-", s)
    s = re.sub(r"[()\s.]", "-", s)
    s = re.sub(r"-+", "-", s).strip("-")
    digits = re.sub(r"\D", "", s)
    if not digits.startswith("0") or len(digits) not in (10, 11):
        return s, "電話番号要確認"
    # 既に正しい区切りがあればそれを尊重（市外局番の桁数が4桁の地域などに対応）
    if re.fullmatch(r"0\d{1,3}-\d{1,4}-\d{4}", s):
        return s, ""
    if len(digits) == 11:
        return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}", ""
    if digits.startswith("0120"):
        return f"{digits[:4]}-{digits[4:7]}-{digits[7:]}", ""
    if digits[:2] in ("03", "06"):
        return f"{digits[:2]}-{digits[2:6]}-{digits[6:]}", ""
    return f"{digits[:3]}-{digits[3:6]}-{digits[6:]}", ""


def normalize_address(addr):
    """(正規化後の住所, 都道府県, 備考) を返す。"""
    s = nfkc(addr)
    if not s:
        return "", "", "住所欠損"
    s = re.sub(r"(?<=\d)[" + DASHES + r"](?=\d)", "-", s)
    s = re.sub(r"\s+", "", s)
    pref = next((p for p in PREFECTURES if s.startswith(p)), "")
    if not pref:
        m = re.search("|".join(PREFECTURES), s)  # 先頭にない場合（郵便番号付きなど）
        pref = m.group(0) if m else ""
    return s, pref, ("" if pref else "都道府県不明")


def dedupe_key(name, addr):
    """重複判定キー: 法人格の位置（前株/後株）・空白・大小文字の違いを無視。"""
    n = re.sub("|".join(CORP_NAMES), "", name)
    a = re.sub(r"\s+", "", addr).casefold()
    a = re.sub(r"(丁目|番地|番)(?=\d)", "-", a)      # 6丁目5番1号 -> 6-5-1 のように揃えて比較
    a = re.sub(r"(丁目|番地|番|号)$", "", a)
    return re.sub(r"\s+", "", n).casefold(), a


def clean(df, log=print):
    summary = {"元データ件数": len(df)}
    out = pd.DataFrame({"元行": range(2, len(df) + 2)})  # CSV上の行番号（ヘッダーが1行目）
    out["会社名"] = df["会社名"].map(normalize_company)
    notes = [[] for _ in range(len(df))]

    phones = df["電話番号"].map(normalize_phone)
    addrs = df["住所"].map(normalize_address)
    out["電話番号"] = [p[0] for p in phones]
    out["住所"] = [a[0] for a in addrs]
    out["都道府県"] = [a[1] for a in addrs]
    for i in range(len(df)):
        notes[i] += [n for n in (phones[i][1], addrs[i][2]) if n]

    # 会社名欠損は営業リストとして使えないので除外
    no_name = out["会社名"] == ""
    for r in out.loc[no_name, "元行"]:
        log(f"  [除外] 行{r}: 会社名が空のため除外")
    summary["会社名欠損で除外"] = int(no_name.sum())
    keep = ~no_name

    # 重複削除（会社名＋住所）。先に出現した行を残す
    seen, dup_mask = {}, [False] * len(out)
    for i, row in out.iterrows():
        if not keep[i]:
            continue
        k = dedupe_key(row["会社名"], row["住所"])
        if k in seen:
            dup_mask[i] = True
            log(f"  [重複] 行{row['元行']}: {row['会社名']} を削除（行{seen[k]}と重複）")
        else:
            seen[k] = row["元行"]
    summary["重複削除数"] = sum(dup_mask)

    out["備考"] = ["、".join(n) for n in notes]
    result = out[keep & ~pd.Series(dup_mask)].reset_index(drop=True)
    result.insert(0, "No", range(1, len(result) + 1))
    summary["有効リスト件数"] = len(result)
    return result[["No", "会社名", "都道府県", "住所", "電話番号", "備考"]], summary


def display_width(text):
    return sum(2 if unicodedata.east_asian_width(c) in "WFA" else 1 for c in str(text))


def write_excel(df, path):
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="営業リスト")
    wb = load_workbook(path)
    ws = wb["営業リスト"]
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill = PatternFill("solid", start_color="1F4E78")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", name="Yu Gothic")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Yu Gothic")
            c.border = border
    for c in ws[1]:
        c.border = border
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    for col in ws.columns:
        longest = max(display_width(c.value) for c in col if c.value is not None)
        ws.column_dimensions[col[0].column_letter].width = min(longest + 4, 60)
    wb.save(path)


def load_input(path):
    """CSV（UTF-8 / Shift_JIS）または Excel を文字列として読み込む。"""
    path = str(path)
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(path, dtype=str, keep_default_na=False)
    else:
        try:
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        except UnicodeDecodeError:
            df = pd.read_csv(path, dtype=str, encoding="cp932", keep_default_na=False)
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"必須列がありません: {', '.join(missing)}（列名: {', '.join(df.columns)}）")
    return df


def run(input_path, output_path, log=print):
    """読み込み→クレンジング→Excel出力。サマリーdictを返す。GUI/CLI共通。"""
    log(f"読み込み: {input_path}")
    df = load_input(input_path)
    log("--- 処理ログ ---")
    result, s = clean(df, log)
    write_excel(result, output_path)
    s["要確認件数"] = int((result["備考"] != "").sum())
    return s


def main():
    ap = argparse.ArgumentParser(description="営業リストのクレンジング")
    ap.add_argument("input", nargs="?", default=str(BASE_DIR / "raw_companies.csv"))
    ap.add_argument("output", nargs="?", default=str(BASE_DIR / "cleaned_sales_list.xlsx"))
    args = ap.parse_args()

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    try:
        s = run(args.input, args.output)
    except FileNotFoundError:
        sys.exit(f"入力ファイルが見つかりません: {args.input}\n（サンプルは python make_sample_data.py で作成できます）")
    except ValueError as e:
        sys.exit(str(e))
    except PermissionError:
        sys.exit(f"保存できません。Excelで開いている場合は閉じてください: {args.output}")

    print("--- サマリー ---")
    print(f"元データ件数     : {s['元データ件数']}件")
    print(f"会社名欠損で除外 : {s['会社名欠損で除外']}件")
    print(f"重複削除数       : {s['重複削除数']}件")
    print(f"有効リスト件数   : {s['有効リスト件数']}件")
    print(f"要確認(備考あり) : {s['要確認件数']}件")
    print(f"出力: {args.output}")


if __name__ == "__main__":
    main()

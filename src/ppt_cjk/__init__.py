"""為 .pptx 指定中日韓字型,不動西文字型。

PowerPoint 的每段文字有三個獨立的字型欄位:

    <a:latin>  西文(英數字)
    <a:ea>     中日韓  ← 這個工具處理的
    <a:cs>     複雜文字(阿拉伯文、希伯來文等)

Mac 版 PowerPoint 的介面沒有開放 <a:ea>,所以中文只能靠系統遞補。
遞補的字型不會寫進檔案,因此無法內嵌、換台電腦就變樣。
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import quoteattr

__version__ = "0.1.0"

# DrawingML 慣用 a: 前綴,但保留彈性
LATIN = re.compile(r"<(?P<p>\w+):latin\b[^>]*/>")
EA_ANY = re.compile(r"<(?P<p>\w+):ea\b[^>]*/>")
TYPEFACE = re.compile(r'typeface="([^"]*)"')

SUFFIXES = (".pptx", ".potx", ".ppsx")


def _escape(name: str) -> str:
    """字型名稱轉成安全的 XML 屬性值(去掉 quoteattr 補的外層引號)。"""
    return quoteattr(name)[1:-1]


def transform(xml: str, font: str) -> tuple[str, int, int]:
    """回傳 (新XML, 覆寫數, 新增數)。"""
    safe = _escape(font)
    replaced = 0
    inserted = 0

    def sub_ea(m: re.Match) -> str:
        nonlocal replaced
        cur = TYPEFACE.search(m.group(0))
        if cur and cur.group(1) == font:
            return m.group(0)
        replaced += 1
        return f'<{m.group("p")}:ea typeface="{safe}"/>'

    xml = EA_ANY.sub(sub_ea, xml)

    # 在每個 <a:latin/> 後面補 <a:ea/>,除非緊接著已經有一個。
    # <a:ea> 在 schema 中必須排在 <a:latin> 之後、<a:cs> 之前。
    def sub_latin(m: re.Match) -> str:
        nonlocal inserted
        prefix = m.group("p")
        tail = xml[m.end():m.end() + len(prefix) + 5]
        if tail.startswith(f"<{prefix}:ea"):
            return m.group(0)
        inserted += 1
        return m.group(0) + f'<{prefix}:ea typeface="{safe}"/>'

    xml = LATIN.sub(sub_latin, xml)
    return xml, replaced, inserted


def collect_fonts(xml: str) -> set[tuple[str, str]]:
    """列出這份 XML 用到的所有字型名稱。"""
    found: set[tuple[str, str]] = set()
    for m in re.finditer(r"<\w+:(latin|ea|cs)\b[^>]*/>", xml):
        t = TYPEFACE.search(m.group(0))
        if t:
            found.add((m.group(1), t.group(1) or "(空白 → 靠系統遞補)"))
    return found


def is_target(name: str) -> bool:
    return name.startswith("ppt/") and name.endswith(".xml") and "/_rels/" not in name


def _report(zin: zipfile.ZipFile) -> None:
    latin: set[str] = set()
    ea: set[str] = set()
    for item in zin.namelist():
        if not is_target(item):
            continue
        for kind, name in collect_fonts(zin.read(item).decode("utf-8", "replace")):
            if kind == "latin":
                latin.add(name)
            elif kind == "ea":
                ea.add(name)

    print("西文 <a:latin>:")
    for n in sorted(latin) or ["(無)"]:
        print(f"    {n}")
    print("中日韓 <a:ea>:")
    for n in sorted(ea) or ["(完全沒有指定 → 全靠系統遞補)"]:
        print(f"    {n}")


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="ppt-cjk",
        description="為 .pptx 指定中日韓字型,西文字型維持不變。",
    )
    ap.add_argument("input", type=Path, help="來源 .pptx")
    ap.add_argument(
        "-f", "--font", default="Heiti TC",
        help='中日韓字型名稱(預設: "Heiti TC")',
    )
    ap.add_argument(
        "-o", "--output", type=Path,
        help="輸出路徑(預設: <輸入檔名>_fixed.pptx)",
    )
    ap.add_argument("--in-place", action="store_true", help="直接覆寫原檔")
    ap.add_argument("--dry-run", action="store_true", help="只顯示會改什麼,不寫檔")
    ap.add_argument("--report", action="store_true", help="列出目前用到的字型後結束")
    ap.add_argument("-V", "--version", action="version", version=f"%(prog)s {__version__}")
    return ap


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    src: Path = args.input
    if not src.is_file():
        print(f"找不到檔案: {src}", file=sys.stderr)
        return 1
    if src.suffix.lower() not in SUFFIXES:
        print(f"不是 PowerPoint 檔案: {src.name}", file=sys.stderr)
        return 1

    try:
        zin = zipfile.ZipFile(src)
    except zipfile.BadZipFile:
        print(f"無法讀取(不是有效的 .pptx): {src.name}", file=sys.stderr)
        return 1

    with zin:
        if args.report:
            _report(zin)
            return 0

        if args.in_place:
            dst = src
        else:
            dst = args.output or src.with_name(f"{src.stem}_fixed{src.suffix}")
            if dst.resolve() == src.resolve():
                print("輸出路徑和輸入相同,若確定要覆寫請加 --in-place", file=sys.stderr)
                return 1

        payload = []
        total_r = total_i = 0
        touched = []

        for info in zin.infolist():
            data = zin.read(info.filename)
            if is_target(info.filename):
                new, r, i = transform(data.decode("utf-8"), args.font)
                if r or i:
                    total_r += r
                    total_i += i
                    touched.append((info.filename, r, i))
                    data = new.encode("utf-8")
            payload.append((info, data))

        for name, r, i in touched:
            print(f"  {name:44} 覆寫 {r:3}  新增 {i:3}")

        if not touched:
            print("沒有需要修改的地方。")
            print("若中文原本就是遞補來的,請先用 --report 確認檔案裡有 <a:latin> 指定。")
            return 0

        print(
            f"\n共 {len(touched)} 個檔案,覆寫 {total_r} 處、新增 {total_i} 處"
            f" → 中日韓字型設為「{args.font}」"
        )

        if args.dry_run:
            print("(--dry-run,未寫入任何檔案)")
            return 0

        tmp = dst.with_suffix(dst.suffix + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info, data in payload:
                out = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                out.compress_type = info.compress_type
                out.external_attr = info.external_attr
                out.internal_attr = info.internal_attr
                out.create_system = info.create_system
                zout.writestr(out, data)

    shutil.move(str(tmp), str(dst))
    print(f"已輸出: {dst}")
    print("\n接著在 PowerPoint 開啟這個檔案並按 ⌘S,才會觸發字型內嵌。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

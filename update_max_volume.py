"""Make the "Max Volume (MB)" label on each refinery sheet follow Tabel MM.

Usage:
    python update_max_volume.py IN.xlsx OUT.xlsx

What it changes (only on refinery sheets that have a "Batasan Kilang" column):
  * "Max Volume (MB)" becomes a formula that shows the same number the 1s use
    (Batasan Kilang, which comes from 'Impor - Rasio & Batasan' = Tabel MM):
        "(Max 1035 MB)"
    If the crude only passes pour point via CIB (PP Terima not √, PP CIB √),
    the limit is capped at Setting!B5 (CIB max) and ", via CIB Only" is added.  If Tabel MM has no number, the label is empty.
  * BPP "Max CD IV" / "Max CD V" read their own Tabel MM column
    (Setting batasan 1 / batasan 2 for that sheet).
  * The table's calculated-column formula is set too, so new rows fill in.

MC sheets (mixes) are not touched: they have no Batasan Kilang and their labels
hold blend ratios that are not in Tabel MM.

The workbook is edited at XML level so tables, comments and validations stay.
"""
import posixpath
import re
import sys
import zipfile
from xml.sax.saxutils import escape

MM = "'Impor - Rasio & Batasan'"


def col2num(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def num2col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    return m[1], int(m[2])


def label_formula(t, has_pp_cib):
    r = lambda c: f"{t}[[#This Row],[{c}]]"
    bat = r("Batasan Kilang")
    if not has_pp_cib:
        return f'IF(ISNUMBER({bat}),"(Max "&ROUND({bat},2)&" MB)","")'
    # CIB-only = SPM pour point not OK but CIB pour point OK (same test as Status Filter)
    cib = f'AND({r("PP Terima")}<>"\u221a",{r("PP CIB")}="\u221a")'
    return (f'IF(ISNUMBER({bat}),"(Max "&ROUND(IF({cib},MIN({bat},Setting!$B$5),{bat}),2)'
            f'&" MB"&IF({cib},", via CIB Only","")&")","")')


def cdu_formula(t, setting_cell):
    nm = f"{t}[[#This Row],[Nama Tabel MM]]"
    v = f"INDEX({MM}!$A$2:$Z$401,MATCH({nm},{MM}!$A$2:$A$401,0),{setting_cell})"
    return (f'IF({setting_cell}=0,"",IFERROR(IF(ISNUMBER({v}),"(Max "&ROUND({v},2)&" MB)",""),""))')


def main(src, dst):
    zin = zipfile.ZipFile(src)
    files = {n: zin.read(n) for n in zin.namelist()}
    wb = files["xl/workbook.xml"].decode()
    rels = files["xl/_rels/workbook.xml.rels"].decode()
    rid = {}
    for tag in re.findall(r"<Relationship [^>]*>", rels):
        rid[re.search(r'Id="([^"]+)"', tag)[1]] = re.search(r'Target="([^"]+)"', tag)[1]

    report = []
    for name, r in re.findall(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wb):
        tgt = rid[r]
        sp = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath("xl/" + tgt)
        srel = posixpath.join(posixpath.dirname(sp), "_rels", posixpath.basename(sp) + ".rels")
        if srel not in files:
            continue
        tabs = re.findall(r'Target="([^"]*tables/[^"]+)"', files[srel].decode())
        for t in tabs:
            tp = posixpath.normpath(posixpath.join(posixpath.dirname(sp), t))
            tx = files[tp].decode()
            cols = re.findall(r'<tableColumn [^>]*?name="([^"]+)"', tx)
            if "Batasan Kilang" not in cols or "Max Volume (MB)" not in cols:
                continue
            tname = re.search(r'<table [^>]*? name="([^"]+)"', tx)[1]
            a, b = re.search(r'<table [^>]*? ref="([^"]+)"', tx)[1].split(":")
            c0, r0 = split_ref(a)
            _, r1 = split_ref(b)
            colletter = {c: num2col(col2num(c0) + i) for i, c in enumerate(cols)}
            sx = files[sp].decode()

            todo = {"Max Volume (MB)": label_formula(tname, "PP CIB" in cols and "PP Terima" in cols)}
            if "Max CD IV" in cols:
                m = re.search(r"Setting!\$AG\$(\d+)", sx)
                todo["Max CD IV"] = cdu_formula(tname, f"Setting!$AG${m[1]}")
                todo["Max CD V"] = cdu_formula(tname, f"Setting!$AH${m[1]}")

            for cname, f in todo.items():
                L = colletter[cname]
                targets = {f"{L}{i}" for i in range(r0 + 1, r1 + 1)}
                # shared-formula safety: a master we overwrite must not feed cells we keep
                for m in re.finditer(r'<c r="([A-Z]+\d+)"[^>]*>(?:(?!</c>).)*?<f t="shared" ref="([^"]+)"[^>]*si="(\d+)"', sx):
                    if m[1] in targets:
                        ra, rb = (m[2].split(":") + [m[2]])[:2]
                        (ca, ia), (cb, ib) = split_ref(ra), split_ref(rb)
                        keep = {f"{num2col(c)}{i}" for c in range(col2num(ca), col2num(cb) + 1)
                                for i in range(ia, ib + 1)} - targets
                        if keep:
                            sys.exit(f"{name}: shared formula {m[1]} also feeds {sorted(keep)[:5]}; aborting")
                style = None
                fx = escape(f)
                for i in range(r0 + 1, r1 + 1):
                    ref = f"{L}{i}"
                    cm = re.search(rf'<c r="{ref}"(?: [^>]*)?(?:/>|>.*?</c>)', sx, re.S)
                    if cm:
                        s = re.search(r' s="(\d+)"', cm[0])
                        style = s[1] if s else style
                        new = f'<c r="{ref}"' + (f' s="{s[1]}"' if s else "") + f' t="str"><f>{fx}</f></c>'
                        sx = sx[:cm.start()] + new + sx[cm.end():]
                    else:
                        rm = re.search(rf'<row r="{i}"[^>]*?(/>|>(.*?)</row>)', sx, re.S)
                        new = f'<c r="{ref}"' + (f' s="{style}"' if style else "") + f' t="str"><f>{fx}</f></c>'
                        if not rm:
                            sys.exit(f"{name}: row {i} missing")
                        if rm[1] == "/>":
                            row = rm[0][:-2] + ">" + new + "</row>"
                        else:
                            body = rm[2]
                            pos = len(body)
                            for cc in re.finditer(r'<c r="([A-Z]+)\d+"', body):
                                if col2num(cc[1]) > col2num(L):
                                    pos = cc.start()
                                    break
                            row = rm[0][: rm.start(2) - rm.start()] + body[:pos] + new + body[pos:] + "</row>"
                        sx = sx[:rm.start()] + row + sx[rm.end():]
                # calculated column formula on the table
                ctag = re.search(rf'<tableColumn [^>]*?name="{re.escape(cname)}"[^>]*?(/>|>.*?</tableColumn>)', tx, re.S)
                head = re.match(r"<tableColumn [^>]*?(?=/?>)", ctag[0])[0]
                inner = "" if ctag[1] == "/>" else re.sub(r"<calculatedColumnFormula>.*?</calculatedColumnFormula>", "", ctag[0][len(head) + 1:-len("</tableColumn>")], flags=re.S)
                tx = tx[:ctag.start()] + head + f"><calculatedColumnFormula>{fx}</calculatedColumnFormula>{inner}</tableColumn>" + tx[ctag.end():]
                report.append(f"{name}: {cname} ({L}{r0+1}:{L}{r1}) -> formula")
            files[sp] = sx.encode()
            files[tp] = tx.encode()

    if "fullCalcOnLoad" not in wb:
        wb = re.sub(r"<calcPr ", '<calcPr fullCalcOnLoad="1" ', wb)
        files["xl/workbook.xml"] = wb.encode()
    files.pop("xl/calcChain.xml", None)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in zin.namelist():
            if n in files:
                zout.writestr(zin.getinfo(n), files[n])
    print("\n".join(report))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])

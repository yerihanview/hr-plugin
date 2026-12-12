"""표준 라이브러리만으로 .xlsx를 읽고 쓰는 최소 구현 (pandas/openpyxl 불필요)."""
import re
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def _col_index(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _text(el):
    return "".join(t.text or "" for t in el.iter(f"{{{NS_M}}}t"))


def read_workbook(path):
    """{시트명: [ {헤더: 값(str)} ... ]} 반환. 첫 번째 비어있지 않은 행을 헤더로 사용."""
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    shared = []
    if "xl/sharedStrings.xml" in names:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        shared = [_text(si) for si in root.findall(f"{{{NS_M}}}si")]
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for sh in wb.find(f"{{{NS_M}}}sheets"):
        target = rmap[sh.get(f"{{{NS_R}}}id")]
        target = target.lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        root = ET.fromstring(z.read(target))
        rows = []
        for row in root.iter(f"{{{NS_M}}}row"):
            vals = {}
            for c in row.findall(f"{{{NS_M}}}c"):
                t = c.get("t")
                v = c.find(f"{{{NS_M}}}v")
                if t == "inlineStr":
                    val = _text(c)
                elif t == "s" and v is not None:
                    val = shared[int(v.text)]
                elif t == "b" and v is not None:
                    val = "TRUE" if v.text == "1" else "FALSE"
                else:
                    val = v.text if v is not None and v.text is not None else ""
                ref = c.get("r")
                idx = _col_index(ref) if ref else len(vals)
                vals[idx] = val.strip() if isinstance(val, str) else val
            if any(x != "" for x in vals.values()):
                rows.append([vals.get(i, "") for i in range(max(vals) + 1)])
        if not rows:
            out[sh.get("name")] = []
            continue
        header = [str(h).strip() for h in rows[0]]
        recs = []
        for r in rows[1:]:
            r = r + [""] * (len(header) - len(r))
            recs.append({h: r[i] for i, h in enumerate(header) if h})
        out[sh.get("name")] = recs
    return out


_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _width(v):
    s = str(v)
    return sum(2 if ord(ch) > 0x1100 else 1 for ch in s)


def write_workbook(path, sheets):
    """sheets: [(시트명, [헤더...], [[값...]...])]. 숫자는 숫자 셀, 나머지는 문자열 셀."""
    z = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    n = len(sheets)
    ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    for i in range(n):
        ct.append(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    ct.append("</Types>")
    z.writestr("[Content_Types].xml", "".join(ct))
    z.writestr("_rels/.rels",
               f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{NS_PKG}">'
               '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    sheets_xml = "".join(
        f'<sheet name="{escape(name[:31])}" sheetId="{i+1}" r:id="rId{i+1}"/>' for i, (name, _, _) in enumerate(sheets))
    z.writestr("xl/workbook.xml",
               f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{NS_M}" xmlns:r="{NS_R}"><sheets>{sheets_xml}</sheets></workbook>')
    rels = "".join(
        f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>'
        for i in range(n))
    rels += f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    z.writestr("xl/_rels/workbook.xml.rels",
               f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{NS_PKG}">{rels}</Relationships>')
    z.writestr("xl/styles.xml",
               f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="{NS_M}">'
               '<fonts count="2"><font><sz val="10"/><name val="맑은 고딕"/></font><font><b/><sz val="10"/><name val="맑은 고딕"/></font></fonts>'
               '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
               '<fill><patternFill patternType="solid"><fgColor rgb="FFDDE5F0"/><bgColor indexed="64"/></patternFill></fill></fills>'
               '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
               '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
               '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
               '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
               '</styleSheet>')
    for si, (name, header, rows) in enumerate(sheets):
        allrows = [header] + rows
        ncol = max((len(r) for r in allrows), default=1)
        widths = [8] * ncol
        for r in allrows:
            for j, v in enumerate(r):
                widths[j] = min(60, max(widths[j], _width(v) + 2))
        cols = "".join(f'<col min="{j+1}" max="{j+1}" width="{w}" customWidth="1"/>' for j, w in enumerate(widths))
        body = []
        for ri, r in enumerate(allrows):
            cells = []
            for j, v in enumerate(r):
                ref = f"{_col_letter(j)}{ri+1}"
                style = ' s="1"' if ri == 0 and header else ""
                if v is None or v == "":
                    continue
                if isinstance(v, bool):
                    v = str(v)
                if isinstance(v, (int, float)):
                    cells.append(f'<c r="{ref}"{style}><v>{v}</v></c>')
                else:
                    txt = escape(_ILLEGAL.sub("", str(v)))
                    cells.append(f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{txt}</t></is></c>')
            body.append(f'<row r="{ri+1}">{"".join(cells)}</row>')
        pane = ('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                if header else "")
        z.writestr(f"xl/worksheets/sheet{si+1}.xml",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{NS_M}">{pane}<cols>{cols}</cols><sheetData>{"".join(body)}</sheetData></worksheet>')
    z.close()


def all_text(path):
    """PII 점검용: xlsx 안의 셀 값·시트 이름을 한 줄에 하나씩 반환.

    XML 원문을 그대로 검사하면 셀 주소(r="A101"), 시트 번호 같은 구조 값이 숫자 사번과 겹쳐
    개인정보로 오탐된다. 그래서 사람이 보는 값(<t>, <v> 텍스트, 시트 이름)만 꺼낸다.
    """
    z = zipfile.ZipFile(path)
    out = []
    for n in z.namelist():
        if not n.endswith(".xml"):
            continue
        try:
            root = ET.fromstring(z.read(n))
        except ET.ParseError:
            out.append(z.read(n).decode("utf-8", "ignore"))  # 해석할 수 없으면 원문 전체를 검사(보수적)
            continue
        for el in root.iter():
            tag = el.tag.rsplit("}", 1)[-1]
            if tag in ("t", "v") and el.text:
                out.append(el.text)
            elif tag == "sheet" and el.get("name"):
                out.append(el.get("name"))
    return "\n".join(out)

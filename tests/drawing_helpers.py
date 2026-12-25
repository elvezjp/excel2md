"""任意の DrawingML を持つ xlsx を組み立てるためのテスト用ヘルパー。"""
import zipfile

import openpyxl

NS = (
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
)
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CELL = 100000  # テストでは1セルを 100000 EMU 四方とみなす


def xfrm(x, y, w, h, extra=""):
    return (f'<a:xfrm {extra}><a:off x="{x * CELL}" y="{y * CELL}"/>'
            f'<a:ext cx="{w * CELL}" cy="{h * CELL}"/></a:xfrm>')


def anchor(content, x=0, y=0, w=2, h=2):
    return (f"<xdr:twoCellAnchor><xdr:from><xdr:col>{x}</xdr:col><xdr:row>{y}</xdr:row></xdr:from>"
            f"<xdr:to><xdr:col>{x + w}</xdr:col><xdr:row>{y + h}</xdr:row></xdr:to>{content}"
            "<xdr:clientData/></xdr:twoCellAnchor>")


def shape(id, text, x=0, y=0, w=2, h=2, preset="rect", text_box=False):
    paragraphs = "".join(f"<a:p><a:r><a:t>{t}</a:t></a:r></a:p>" for t in text.split("\n"))
    box = ' txBox="1"' if text_box else ""
    return (f'<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{id}" name="図形 {id}"/><xdr:cNvSpPr{box}/></xdr:nvSpPr>'
            f'<xdr:spPr>{xfrm(x, y, w, h)}<a:prstGeom prst="{preset}"/></xdr:spPr>'
            f"<xdr:txBody>{paragraphs}</xdr:txBody></xdr:sp>")


def connector(id, start=None, end=None, x=0, y=0, w=0, h=1, heads="end", extra="", preset="straightConnector1"):
    ends = (f'<a:stCxn id="{start}" idx="0"/>' if start else "") + (f'<a:endCxn id="{end}" idx="0"/>' if end else "")
    line = ('<a:headEnd type="triangle"/>' if heads in ("start", "both") else "") + (
        '<a:tailEnd type="triangle"/>' if heads in ("end", "both") else '<a:tailEnd type="none"/>')
    return (f'<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="{id}" name="コネクタ {id}"/><xdr:cNvCxnSpPr>{ends}'
            f'</xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr>{xfrm(x, y, w, h, extra)}<a:prstGeom prst="{preset}"/>'
            f"<a:ln>{line}</a:ln></xdr:spPr></xdr:cxnSp>")


def picture(id, rel_id, x=0, y=0, w=1, h=1):
    return (f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{id}" name="図 {id}"/></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="{rel_id}"/></xdr:blipFill><xdr:spPr>{xfrm(x, y, w, h)}</xdr:spPr></xdr:pic>')


def graphic_frame(id, name, uri, inner=""):
    return (f'<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="{id}" name="{name}"/></xdr:nvGraphicFramePr>'
            f'<xdr:xfrm/><a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></xdr:graphicFrame>')


def group(content, x, y, w, h, child=None):
    cx, cy, cw, ch = child or (x, y, w, h)
    return (f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="900" name="グループ化"/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>'
            f'<a:off x="{x * CELL}" y="{y * CELL}"/><a:ext cx="{w * CELL}" cy="{h * CELL}"/>'
            f'<a:chOff x="{cx * CELL}" y="{cy * CELL}"/><a:chExt cx="{cw * CELL}" cy="{ch * CELL}"/>'
            f"</a:xfrm></xdr:grpSpPr>{content}</xdr:grpSp>")


def drawing_xml(*anchors):
    return f'<?xml version="1.0" encoding="UTF-8"?><xdr:wsDr {NS}>{"".join(anchors)}</xdr:wsDr>'.encode()


def save_with_drawing(path, *anchors, cells=(("x",),), images=(), parts=()):
    """1シートのブックに図形を埋め込む。

    images は rId1 から、parts (名前, 内容) は rIdP1 から順に参照できる。
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in cells:
        ws.append(row)
    base = path.with_suffix(".base.xlsx")
    wb.save(base)
    with zipfile.ZipFile(base) as src, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b"</worksheet>", f'<drawing xmlns:r="{REL}" r:id="rId1"/></worksheet>'.encode())
            if name == "[Content_Types].xml":
                data = data.replace(b"</Types>", (
                    '<Default Extension="png" ContentType="image/png"/>'
                    '<Override PartName="/xl/drawings/drawing1.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>').encode())
            dst.writestr(name, data)
        rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'
        dst.writestr("xl/worksheets/_rels/sheet1.xml.rels", rels.format(
            f'<Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/>'))
        dst.writestr("xl/drawings/drawing1.xml", drawing_xml(*anchors))
        entries = ""
        for n, data in enumerate(images, start=1):
            entries += f'<Relationship Id="rId{n}" Type="{REL}/image" Target="../media/image{n}.png"/>'
            dst.writestr(f"xl/media/image{n}.png", data)
        for n, (name, data) in enumerate(parts, start=1):
            entries += f'<Relationship Id="rIdP{n}" Type="{REL}/part" Target="/{name}"/>'
            dst.writestr(name, data)
        dst.writestr("xl/drawings/_rels/drawing1.xml.rels", rels.format(entries))
    base.unlink()
    return path

# -*- coding: utf-8 -*-
"""서류 쪽(그림 + 기록된 글자)을 워드(.docx)로 저장
- 바탕: 원장님 서식 그림을 쪽 전체에 '텍스트 뒤'로 깔기
- 글자: 서식 칸 위치에 고정된 글상자(프레임) → 워드에서 클릭해 바로 고칠 수 있음
- 서명: 그림으로 같은 위치에
한 쪽 = A4 (210×297mm), 서식 그림 2480px 기준 좌표를 그대로 환산
"""
import io, os, zipfile
from xml.sax.saxutils import escape

A4_W_TW, A4_H_TW = 11906, 16838           # twips
A4_W_EMU, A4_H_EMU = 7560000, 10692000     # EMU
PX_W = 2480                                # 서식 그림 가로 픽셀
TW = A4_W_TW / PX_W                        # px → twips
EMU = A4_W_EMU / PX_W                      # px → EMU
FONT = "맑은 고딕"

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')


def _pic(rid, did, x_emu, y_emu, cx, cy, behind):
    return (f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
            f'relativeHeight="{did}" behindDoc="{1 if behind else 0}" locked="{1 if behind else 0}" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{int(x_emu)}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{int(y_emu)}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{int(cx)}" cy="{int(cy)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
            f'<wp:docPr id="{did}" name="그림 {did}"/><wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>'
            f'<pic:nvPicPr><pic:cNvPr id="{did}" name="img{did}.png"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
            f'</wp:anchor></w:drawing></w:r>')


def _frame(x_px, y_px, w_px, h_px, text, size_px, jc, shade=False):
    sz = max(12, round(size_px * 0.48))            # 반 포인트 (300dpi 픽셀 → pt)
    shd = '<w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>' if shade else ''
    run = (f'<w:r><w:rPr><w:rFonts w:ascii="{FONT}" w:eastAsia="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/>'
           f'<w:color w:val="141414"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
           f'<w:t xml:space="preserve">{escape(text)}</w:t></w:r>') if text else ''
    return (f'<w:p><w:pPr><w:framePr w:w="{int(w_px * TW)}" w:h="{int(h_px * TW)}" w:hRule="exact" '
            f'w:hSpace="0" w:vSpace="0" w:wrap="notBeside" w:vAnchor="page" w:hAnchor="page" '
            f'w:x="{int(x_px * TW)}" w:y="{int(y_px * TW)}"/>{shd}'
            f'<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="{jc}"/>'
            f'<w:rPr><w:sz w:val="{sz}"/></w:rPr></w:pPr>{run}</w:p>')


def save_docx(pages, path, forms_dir):
    """pages: make_docs 의 쪽 그림들 (im.form, im.items 를 가진 것)"""
    media, rels, body = {}, [], []
    did = [100]

    def add_media(key, data):
        if key not in media:
            rid = f"rId{len(media) + 10}"
            media[key] = (rid, f"media/m{len(media) + 1}.png", data)
            rels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{media[key][1]}"/>')
        return media[key][0]

    for pi, im in enumerate(pages):
        name = getattr(im, "form", None)
        items = getattr(im, "items", [])
        parts = []
        if name:
            rid = add_media("form:" + name, open(os.path.join(forms_dir, name + ".png"), "rb").read())
            did[0] += 1
            parts.append(_pic(rid, did[0], 0, 0, A4_W_EMU, A4_H_EMU, True))
        frames = []
        for it in items:
            if it["t"] == "text":
                size, w = it["size"], it["w"]
                pad = size * 0.6
                fw, fh = w + pad * 2, size * 1.55
                a = it["anchor"]
                if a[0] == "m":
                    x, jc = it["x"] - fw / 2, "center"
                elif a[0] == "r":
                    x, jc = it["x"] - fw, "right"
                else:
                    x, jc = it["x"], "left"
                y = (it["y"] - fh / 2 - size * 0.14) if a[1] == "m" else it["y"]   # 워드 글자 기준선 보정
                frames.append(_frame(x, y, fw, fh, it["s"], size, jc))
            elif it["t"] == "rect":
                x0, y0, x1, y1 = it["box"]
                frames.append(_frame(x0, y0, x1 - x0, y1 - y0, "", 20, "left", shade=True))
            elif it["t"] == "img":
                buf = io.BytesIO()
                it["img"].save(buf, "PNG")
                rid = add_media(f"img:{id(it['img'])}", buf.getvalue())
                did[0] += 1
                parts.append(_pic(rid, did[0], it["x"] * EMU, it["y"] * EMU, it["w"] * EMU, it["h"] * EMU, False))
        body.append(f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>{"".join(parts)}</w:p>')
        body.extend(frames)
        if pi < len(pages) - 1:
            body.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>')

    sect = (f'<w:sectPr><w:pgSz w:w="{A4_W_TW}" w:h="{A4_H_TW}"/>'
            '<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>')
    doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{"".join(body)}{sect}</w:body></w:document>'
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '</Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                 '</Relationships>')
    doc_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(rels) + '</Relationships>')
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", doc_rels)
        for rid, target, data in media.values():
            z.writestr("word/" + target, data)
    return path

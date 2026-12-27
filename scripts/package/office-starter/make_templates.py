# Build start.docx / start.xlsx / start.pptx: empty files that carry a task-pane reference to the toolbox add-in.
# Tested on Microsoft 365 (16.0.20729): the pane must be marked visible (visibility="1") or Office does not load the add-in,
# and the file must not carry the Office.AutoShowTaskpaneWithDocument property (the manifest has no task pane of that name,
# so the pane would show "cannot find the task pane to open").
import io, zipfile, re, sys
import docx, openpyxl, pptx
WE = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
 '<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{7E1C0F3A-5B1D-4C55-9F0B-0FF1CE7001B0}">'
 '<we:reference id="{{ID}}" version="{{VERSION}}" store="developer" storeType="Registry"/><we:alternateReferences/>'
 '<we:properties/><we:bindings/>'
 '<we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></we:webextension>')
TP = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
 '<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">'
 '<wetp:taskpane dockstate="right" visibility="1" width="350" row="1">'
 '<wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>')
TPREL = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
 '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/></Relationships>')
def base(kind):
    b = io.BytesIO()
    # The libraries put their own names in the file properties; replace them so the shipped files only name the toolbox.
    if kind == 'word':
        d = docx.Document(); c = d.core_properties; c.author = c.last_modified_by = 'OfficeToolbox'; c.comments = ''; d.save(b)
    elif kind == 'xl':
        w = openpyxl.Workbook(); w.properties.creator = w.properties.lastModifiedBy = 'OfficeToolbox'; w.save(b)
    else:
        p = pptx.Presentation(); c = p.core_properties; c.author = c.last_modified_by = 'OfficeToolbox'; c.comments = ''
        p.slides.add_slide(p.slide_layouts[6]); p.save(b)
    return b.getvalue()
def build(kind, out):
    src = zipfile.ZipFile(io.BytesIO(base(kind)))
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in src.namelist():
            data = src.read(n)
            if n == '[Content_Types].xml':
                s = data.decode('utf-8')
                s = s.replace('</Types>', '<Override PartName="/%s/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/><Override PartName="/%s/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/></Types>' % (kind, kind))
                if 'Extension="xml"' not in s: s = s.replace('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>')
                data = s.encode('utf-8')
            if n == '_rels/.rels':
                s = data.decode('utf-8')
                s = s.replace('</Relationships>', '<Relationship Id="rIdOtb1" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="%s/webextensions/taskpanes.xml"/></Relationships>' % kind)
                data = s.encode('utf-8')
            z.writestr(n, data)
        z.writestr('%s/webextensions/taskpanes.xml' % kind, TP)
        z.writestr('%s/webextensions/_rels/taskpanes.xml.rels' % kind, TPREL)
        z.writestr('%s/webextensions/webextension1.xml' % kind, WE)
build('word', 'start.docx'); build('xl', 'start.xlsx'); build('ppt', 'start.pptx')

"""Small OOXML writer with cached formula results; no Excel install is required.

Only the features needed for these reports are generated. Existing user workbooks
are read, never rewritten. Formula caches let the local renderer read a report
before Excel has opened it. Excel also recalculates on opening.
"""
from dataclasses import dataclass
from xml.etree.ElementTree import Element,SubElement,tostring
from zipfile import ZipFile,ZIP_DEFLATED
from openpyxl.utils import get_column_letter

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/package/2006/relationships'
@dataclass
class Formula:
    expr:str
    value:object

def xml(e):return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+tostring(e,encoding='utf-8')

def save(path,sheets):
    """sheets: [{name, rows, header=5, widths, formats, bands}]."""
    from pathlib import Path
    Path(path).parent.mkdir(parents=True,exist_ok=True)
    types=Element('Types',xmlns='http://schemas.openxmlformats.org/package/2006/content-types')
    for ext,mime in [('rels','application/vnd.openxmlformats-package.relationships+xml'),('xml','application/xml')]:SubElement(types,'Default',Extension=ext,ContentType=mime)
    SubElement(types,'Override',PartName='/xl/workbook.xml',ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml')
    SubElement(types,'Override',PartName='/xl/styles.xml',ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')
    book=Element('workbook',xmlns=NS);views=SubElement(book,'bookViews');SubElement(views,'workbookView',activeTab='0')
    bs=SubElement(book,'sheets');rels=Element('Relationships',xmlns=REL)
    rootrels=Element('Relationships',xmlns=REL);SubElement(rootrels,'Relationship',Id='rId1',Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',Target='xl/workbook.xml')
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        z.writestr('_rels/.rels',xml(rootrels))
        for i,s in enumerate(sheets,1):
            name=s['name'];rows=s['rows'];maxcol=max(len(r) for r in rows)
            SubElement(types,'Override',PartName=f'/xl/worksheets/sheet{i}.xml',ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
            SubElement(bs,'sheet',name=name,sheetId=str(i),attrib={'{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id':f'rId{i}'})
            SubElement(rels,'Relationship',Id=f'rId{i}',Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',Target=f'worksheets/sheet{i}.xml')
            sheet=Element('worksheet',xmlns=NS);SubElement(sheet,'dimension',ref=f'A1:{get_column_letter(maxcol)}{len(rows)}')
            v=SubElement(SubElement(sheet,'sheetViews'),'sheetView',workbookViewId='0',showGridLines='0')
            header=s.get('header',5)
            SubElement(v,'pane',xSplit='1',ySplit=str(header),topLeftCell=f'B{header+1}',activePane='bottomRight',state='frozen')
            SubElement(sheet,'sheetFormatPr',defaultRowHeight='18')
            cols=SubElement(sheet,'cols')
            for c in range(1,maxcol+1):
                width=s.get('widths',{}).get(c,20)
                SubElement(cols,'col',min=str(c),max=str(c),width=str(width),customWidth='1')
            data=SubElement(sheet,'sheetData')
            for ri,row in enumerate(rows,1):
                rr=SubElement(data,'row',r=str(ri),ht='24' if ri==header or ri in s.get('bands',[]) else ('28' if ri==2 else '18'),customHeight='1')
                for ci,value in enumerate(row,1):
                    style=1 if ri==header else 2 if ri in s.get('bands',[]) else 3 if ri==2 else s.get('formats',{}).get(ri,0)
                    c=SubElement(rr,'c',r=f'{get_column_letter(ci)}{ri}',s=str(style))
                    cached=value.value if isinstance(value,Formula) else value
                    if isinstance(value,Formula):SubElement(c,'f').text=value.expr.lstrip('=')
                    if cached is None:continue
                    if isinstance(cached,(int,float)):
                        SubElement(c,'v').text=str(cached)
                    elif isinstance(value,Formula):
                        c.set('t','str');SubElement(c,'v').text=str(cached)
                    else:
                        c.set('t','inlineStr');SubElement(SubElement(c,'is'),'t').text=str(cached)
            SubElement(sheet,'pageMargins',left='.25',right='.25',top='.4',bottom='.4',header='.2',footer='.2')
            SubElement(sheet,'pageSetup',orientation='landscape',paperSize='9',fitToWidth='1',fitToHeight='0')
            z.writestr(f'xl/worksheets/sheet{i}.xml',xml(sheet))
        SubElement(book,'calcPr',calcId='191029',calcMode='auto',fullCalcOnLoad='1',forceFullCalc='1',iterate='0')
        SubElement(rels,'Relationship',Id=f'rId{len(sheets)+1}',Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',Target='styles.xml')
        z.writestr('xl/workbook.xml',xml(book));z.writestr('xl/_rels/workbook.xml.rels',xml(rels));z.writestr('[Content_Types].xml',xml(types))
        z.writestr('xl/styles.xml',STYLES)

STYLES='''<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="3"><numFmt numFmtId="164" formatCode="#,##0.00;[Red](#,##0.00);–"/><numFmt numFmtId="165" formatCode="#,##0;[Red](#,##0);–"/><numFmt numFmtId="166" formatCode="0.0%"/></numFmts>
<fonts count="3"><font><sz val="10"/><color rgb="FF153D49"/><name val="Helvetica Neue"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Helvetica Neue"/></font><font><b/><sz val="14"/><color rgb="FF055A4B"/><name val="Helvetica Neue"/></font></fonts>
<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF007B63"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8F7F3"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"><alignment vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"><alignment vertical="center"/></xf>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"><alignment vertical="center"/></xf>
<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"><alignment vertical="center"/></xf>
</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'''

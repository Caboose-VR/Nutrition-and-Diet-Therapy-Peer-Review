"""Privacy-aware, per-service Excel export for Wingman Review.

Produces standard XLSX/Office Open XML using the Python standard library only:
no third-party spreadsheet runtime dependencies, no reviewer names, IDs or timestamps.
For rating-only rounds, no free-text comments are exported. Legacy rounds retain their old report behavior.
"""
from __future__ import annotations

from collections import Counter
from datetime import datetime, timezone
from io import BytesIO
import json
import math
import re
import secrets
import xml.etree.ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
XML = 'http://www.w3.org/XML/1998/namespace'
ET.register_namespace('', S)
ET.register_namespace('r', R)

STYLE_BODY = 0
STYLE_TITLE = 1
STYLE_SUBHEAD = 2
STYLE_SECTION = 3
STYLE_HEADER = 4
STYLE_SCORE = 5
STYLE_INTEGER = 6
STYLE_MUTED = 7
STYLE_WRAP = 8
STYLE_WARNING = 9
STYLE_STUDENT = 10
STYLE_BODY_BORDER = 11
STYLE_SCORE_BORDER = 12


def tag(ns, name):
    return '{%s}%s' % (ns, name)


def xml_bytes(node):
    result=ET.tostring(node, encoding='utf-8', xml_declaration=True)
    # Some Excel-compatible readers expect default namespaces on package roots.
    if node.tag.startswith('{'+P+'}') or node.tag.startswith('{'+CT+'}'):
        result=result.replace(b'xmlns:ns0=',b'xmlns=').replace(b'ns0:',b'')
    return result


def excel_col(index):
    label = ''
    while index:
        index, remainder = divmod(index-1, 26)
        label = chr(65+remainder)+label
    return label


def cell_ref(row, col):
    return excel_col(col)+str(row)


def text_cell(value):
    # Excel/OOXML does not permit most XML control characters.
    val = str(value if value is not None else '')
    val = ''.join(char for char in val if char in '\t\n\r' or ord(char)>=32 and not (0xD800<=ord(char)<=0xDFFF) and ord(char)<=0x10FFFF)
    return val[:32767]


class Sheet:
    def __init__(self, name):
        self.name = name
        self.cells = {}
        self.heights = {}
        self.widths = {}
        self.merges = []
        self.links = []
        self.freeze = 0
        self.filter = None
        self.max_col = 1
        self.max_row = 1

    def put(self, row, col, value, style=STYLE_BODY):
        if value is not None:
            self.cells[(row, col)] = (value, style)
        self.max_row = max(self.max_row, row)
        self.max_col = max(self.max_col, col)

    def band(self, row, end_col, text, style=STYLE_SECTION, height=26):
        self.put(row, 1, text, style)
        if end_col>1:
            self.merges.append((row, 1, row, end_col))
        self.heights[row] = height
        self.max_col = max(self.max_col, end_col)

    def head(self, row, labels):
        for col, value in enumerate(labels,1):
            self.put(row,col,value,STYLE_HEADER)
        self.heights[row] = 28

    def xml(self):
        root = ET.Element(tag(S,'worksheet'))
        dim=ET.SubElement(root,tag(S,'dimension'), {'ref':f'A1:{cell_ref(self.max_row,self.max_col)}'})
        views=ET.SubElement(root,tag(S,'sheetViews'))
        view=ET.SubElement(views,tag(S,'sheetView'),{'workbookViewId':'0'})
        if self.freeze:
            ET.SubElement(view,tag(S,'pane'),{'ySplit':str(self.freeze),'topLeftCell':f'A{self.freeze+1}','activePane':'bottomLeft','state':'frozen'})
        ET.SubElement(root,tag(S,'sheetFormatPr'),{'defaultRowHeight':'17'})
        if self.widths:
            cols=ET.SubElement(root,tag(S,'cols'))
            for c,width in sorted(self.widths.items()):
                ET.SubElement(cols,tag(S,'col'),{'min':str(c),'max':str(c),'width':str(width),'customWidth':'1'})
        data=ET.SubElement(root,tag(S,'sheetData'))
        by_row={}
        for (row,col),(value,style) in self.cells.items():
            by_row.setdefault(row,[]).append((col,value,style))
        for row in sorted(set(by_row)|set(self.heights)):
            attrs={'r':str(row)}
            if row in self.heights:attrs.update(ht=str(self.heights[row]),customHeight='1')
            row_node=ET.SubElement(data,tag(S,'row'),attrs)
            for col,value,style in sorted(by_row.get(row,[])):
                attrs={'r':cell_ref(row,col),'s':str(style)}
                if isinstance(value,(int,float)) and not isinstance(value,bool) and math.isfinite(value):
                    node=ET.SubElement(row_node,tag(S,'c'),attrs)
                    ET.SubElement(node,tag(S,'v')).text=str(value)
                else:
                    attrs['t']='inlineStr'
                    node=ET.SubElement(row_node,tag(S,'c'),attrs)
                    inline=ET.SubElement(node,tag(S,'is'))
                    t=ET.SubElement(inline,tag(S,'t'),{tag(XML,'space'):'preserve'})
                    t.text=text_cell(value)
        if self.merges:
            merged=ET.SubElement(root,tag(S,'mergeCells'),{'count':str(len(self.merges))})
            for r1,c1,r2,c2 in self.merges:
                ET.SubElement(merged,tag(S,'mergeCell'),{'ref':f'{cell_ref(r1,c1)}:{cell_ref(r2,c2)}'})
        if self.filter:
            ET.SubElement(root,tag(S,'autoFilter'),{'ref':self.filter})
        if self.links:
            links=ET.SubElement(root,tag(S,'hyperlinks'))
            for row,col,loc in self.links:
                ET.SubElement(links,tag(S,'hyperlink'),{'ref':cell_ref(row,col),'location':loc,'tooltip':'Open student worksheet'})
        ET.SubElement(root,tag(S,'pageMargins'),{'left':'.35','right':'.35','top':'.6','bottom':'.6','header':'.25','footer':'.25'})
        return xml_bytes(root)


def stylesheet():
    styles=ET.Element(tag(S,'styleSheet'))
    fonts=ET.SubElement(styles,tag(S,'fonts'),{'count':'7'})
    # normal, title, subtitle, section, table header, bold, muted
    variants=[(11,False,'1F3447'),(17,True,'FFFFFF'),(12,True,'174457'),(11,True,'FFFFFF'),(10,True,'FFFFFF'),(11,True,'153D4E'),(10,False,'647987')]
    for size,bold,color in variants:
        f=ET.SubElement(fonts,tag(S,'font'))
        if bold:ET.SubElement(f,tag(S,'b'))
        ET.SubElement(f,tag(S,'sz'),{'val':str(size)})
        ET.SubElement(f,tag(S,'color'),{'rgb':'FF'+color})
        ET.SubElement(f,tag(S,'name'),{'val':'Aptos'})
    fills=ET.SubElement(styles,tag(S,'fills'),{'count':'7'})
    ET.SubElement(fills,tag(S,'fill')).append(ET.Element(tag(S,'patternFill'),{'patternType':'none'}))
    ET.SubElement(fills,tag(S,'fill')).append(ET.Element(tag(S,'patternFill'),{'patternType':'gray125'}))
    for color in ('15364A','087D79','DDF2EC','FFF3D3','F1F6F8'):
        fill=ET.SubElement(fills,tag(S,'fill'))
        pattern=ET.SubElement(fill,tag(S,'patternFill'),{'patternType':'solid'})
        ET.SubElement(pattern,tag(S,'fgColor'),{'rgb':'FF'+color})
        ET.SubElement(pattern,tag(S,'bgColor'),{'indexed':'64'})
    borders=ET.SubElement(styles,tag(S,'borders'),{'count':'2'})
    for border_style in ('none','thin'):
        border=ET.SubElement(borders,tag(S,'border'))
        for side in ('left','right','top','bottom'):
            opts={'style':'hair'} if border_style=='thin' and side=='bottom' else {}
            child=ET.SubElement(border,tag(S,side),opts)
            if opts:ET.SubElement(child,tag(S,'color'),{'rgb':'FFDCE7EB'})
        ET.SubElement(border,tag(S,'diagonal'))
    csx=ET.SubElement(styles,tag(S,'cellStyleXfs'),{'count':'1'})
    ET.SubElement(csx,tag(S,'xf'),{'numFmtId':'0','fontId':'0','fillId':'0','borderId':'0'})
    xfs=ET.SubElement(styles,tag(S,'cellXfs'),{'count':'13'})
    # font, fill, border, number format, alignment
    desc=[(0,0,0,0,'left',False),(1,2,0,0,'left',False),(2,4,0,0,'left',False),
          (3,2,0,0,'left',False),(4,3,0,0,'center',True),(0,0,1,2,'center',False),
          (0,0,1,1,'center',False),(6,0,0,0,'left',False),(0,0,1,0,'left',True),
          (5,5,0,0,'left',True),(5,4,1,0,'left',False),(0,0,1,0,'left',False),
          (0,0,1,2,'center',False)]
    for font,fill,border,numfmt,alignment,wrap in desc:
        xf=ET.SubElement(xfs,tag(S,'xf'),{'numFmtId':str(numfmt),'fontId':str(font),'fillId':str(fill),'borderId':str(border),'xfId':'0','applyAlignment':'1'})
        ET.SubElement(xf,tag(S,'alignment'),{'horizontal':alignment,'vertical':'center','wrapText':'1' if wrap else '0'})
    styles_list=ET.SubElement(styles,tag(S,'cellStyles'),{'count':'1'})
    ET.SubElement(styles_list,tag(S,'cellStyle'),{'name':'Normal','xfId':'0','builtinId':'0'})
    return xml_bytes(styles)


def xlsx(sheets):
    workbook=ET.Element(tag(S,'workbook'))
    views=ET.SubElement(workbook,tag(S,'bookViews'))
    ET.SubElement(views,tag(S,'workbookView'),{'activeTab':'0'})
    sheetlist=ET.SubElement(workbook,tag(S,'sheets'))
    for i,sheet in enumerate(sheets,1):
        ET.SubElement(sheetlist,tag(S,'sheet'),{'name':sheet.name,'sheetId':str(i),tag(R,'id'):f'rId{i}'})
    ET.SubElement(workbook,tag(S,'calcPr'),{'calcId':'191029','calcMode':'auto'})
    rel=ET.Element(tag(P,'Relationships'))
    for i in range(1,len(sheets)+1):
        ET.SubElement(rel,tag(P,'Relationship'),{'Id':f'rId{i}','Type':R+'/worksheet','Target':f'worksheets/sheet{i}.xml'})
    ET.SubElement(rel,tag(P,'Relationship'),{'Id':f'rId{len(sheets)+1}','Type':R+'/styles','Target':'styles.xml'})
    root_rels=ET.Element(tag(P,'Relationships'))
    ET.SubElement(root_rels,tag(P,'Relationship'),{'Id':'rId1','Type':R+'/officeDocument','Target':'xl/workbook.xml'})
    types=ET.Element(tag(CT,'Types'))
    for extension,content in (('rels','application/vnd.openxmlformats-package.relationships+xml'),('xml','application/xml')):
        ET.SubElement(types,tag(CT,'Default'),{'Extension':extension,'ContentType':content})
    for path,content in (('/xl/workbook.xml','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'),('/xl/styles.xml','application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')):
        ET.SubElement(types,tag(CT,'Override'),{'PartName':path,'ContentType':content})
    for i in range(1,len(sheets)+1):
        ET.SubElement(types,tag(CT,'Override'),{'PartName':f'/xl/worksheets/sheet{i}.xml','ContentType':'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'})
    result=BytesIO()
    with ZipFile(result,'w',ZIP_DEFLATED,compresslevel=6) as out:
        out.writestr('[Content_Types].xml',xml_bytes(types))
        out.writestr('_rels/.rels',xml_bytes(root_rels))
        out.writestr('xl/workbook.xml',xml_bytes(workbook))
        out.writestr('xl/_rels/workbook.xml.rels',xml_bytes(rel))
        out.writestr('xl/styles.xml',stylesheet())
        for i,sheet in enumerate(sheets,1):out.writestr(f'xl/worksheets/sheet{i}.xml',sheet.xml())
    return result.getvalue()


def mean(items):
    return sum(items)/len(items) if items else None


def score_values(reviews,ids):
    return [review.get('ratings',{}).get(ident) for review in reviews for ident in ids if type(review.get('ratings',{}).get(ident)) is int and 1<=review['ratings'][ident]<=5]


def branch_for_name(name):
    prefix=name.strip().split()[0].rstrip('.').upper() if name.strip() else ''
    if prefix in {'PV1','PV2','PVT','PFC','SPC','CPL','SGT','SSG','SFC','MSG','1SG','SGM','CSM','SMA'}:return 'Army'
    if prefix in {'AB','AMN','A1C','SRA','SSGT','TSGT','MSGT','SMSGT','CMSGT','CMSAF'}:return 'Air Force'
    return 'Unclassified'


def unique_sheet_name(name,taken):
    cleaned=re.sub(r'[\\/\[\]\:\?\*]',' ',name).strip(" ' ") or 'Student'
    cleaned=''.join(c for c in cleaned if ord(c)>=32)
    for i in range(100):
        suffix='' if i==0 else f' ({i+1})'
        proposed=cleaned[:31-len(suffix)].rstrip()+suffix
        if proposed.casefold() not in taken:
            taken.add(proposed.casefold())
            return proposed
    raise ValueError('Could not assign unique worksheet names.')


def build_report(config, submissions, survey, branch, expected_counts):
    """Return XLSX bytes with service summary and one sheet per student.

    Reviewer identifiers and timestamps are excluded. Rating-only surveys omit written
    feedback completely; legacy surveys can still export their older written prompts.
    """
    if branch not in ('Army','Air Force'):
        raise ValueError('Export requires the Army or Air Force branch.')
    roster=[student for student in config['roster'] if branch_for_name(student['name'])==branch]
    if not roster:raise ValueError('No students from this service are on the current roster.')
    by_target={student['id']:[] for student in roster}
    for entry in submissions.values():
        for review in entry.get('reviews',[]):
            target=review.get('targetId')
            if target in by_target:
                by_target[target].append({'ratings':review.get('ratings',{}),
                                          'leadership':review.get('leadership',''),
                                          'blindspot':review.get('blindspot','')})
    groups=survey['groups']
    ids=[item[0] for g in groups for item in g['items']]
    stats=[]
    for student in roster:
        reviews=by_target[student['id']]
        overall=mean(score_values(reviews,ids))
        categories=[mean(score_values(reviews,[item[0] for item in g['items']])) for g in groups]
        stats.append({'student':student,'reviews':reviews,'overall':overall,'groups':categories})
    stats.sort(key=lambda s:(s['overall'] is None,-(s['overall'] if s['overall'] is not None else 0),s['student']['name'].casefold()))
    # Shared places for scores that round to the same displayed hundredth (1, 1, 3).
    previous_score=None
    for i,stat in enumerate(stats,1):
        val=round(stat['overall'],2) if stat['overall'] is not None else None
        stat['rank']=None if val is None else (previous_rank if val==previous_score else i)
        if val is not None:previous_score,previous_rank=val,stat['rank']
    taken={'service summary'}
    for stat in stats:stat['tab']=unique_sheet_name(stat['student']['name'],taken)

    summary=Sheet('Service Summary')
    summary_cols=6+len(groups)
    summary.widths={1:28,2:19,3:12,4:17,5:18,6:17}
    summary.widths.update({col:17 for col in range(7,summary_cols+1)})
    summary.band(1,summary_cols,f'WINGMAN REVIEW  •  {branch.upper()} RESULTS',STYLE_TITLE,37)
    summary.band(2,summary_cols,config['title'],STYLE_SUBHEAD,26)
    summary.put(3,1,'Ranking applies ONLY within this service.',STYLE_SUBHEAD)
    summary.merges.append((3,1,3,summary_cols))
    summary.put(4,1,'Score = mean of observed 1–5 responses; N/O excluded. Ties share a rank. Unrated trainees are unranked.',STYLE_MUTED)
    summary.merges.append((4,1,4,summary_cols))
    privacy_note=('No reviewer identities, timestamps, or written comments. Treat anonymous scores as confidential.'
                  if not survey.get('written') else
                  'No reviewer identities or timestamps included. For instructor use; review verbatim comments before sharing.')
    summary.put(5,1,privacy_note,STYLE_WARNING)
    summary.merges.append((5,1,5,summary_cols));summary.heights[5]=30
    summary.head(7,['Student','Worksheet','Service rank','Overall / 5','Reviews in','Reviews possible',*[g['short'][:22] for g in groups]])
    summary.max_col=summary_cols
    for pos,stat in enumerate(stats,8):
        student=stat['student'];reviews=stat['reviews']
        vals=[student['name'],stat['tab'],stat['rank'],stat['overall'],len(reviews),expected_counts.get(student['id'],0),*stat['groups']]
        for col,value in enumerate(vals,1):
            summary.put(pos,col,value, STYLE_STUDENT if col==1 else STYLE_INTEGER if col in (3,5,6) else STYLE_SCORE if col==4 or col>=7 else STYLE_BODY_BORDER)
        summary.links.append((pos,2,"'%s'!A1" % stat['tab'].replace("'","''")))
    summary.filter=f'A7:{excel_col(summary_cols)}{7+len(stats)}'
    summary.freeze=7
    summary.band(9+len(stats),summary_cols,'HOW TO READ THE REPORT',STYLE_SECTION)
    notes=[
        'Rank compares trainees within this service only (highest overall rating is 1).',
        'A missing rank means no numerical peer ratings were received; N/O is not scored.',
        'Individual tabs show anonymous numeric rating patterns, but small groups may still permit inference.',
    ]
    if survey.get('written'):
        notes.append('Older survey comments can reveal authors through wording. Review before sharing.')
    else:
        notes.append('This NADT leadership survey collects NO free-text peer comments.')
    for j,note in enumerate(notes,10+len(stats)):
        summary.put(j,1,note,STYLE_MUTED)
        summary.merges.append((j,1,j,summary_cols));summary.heights[j]=25
    sheets=[summary]

    for stat in stats:
        sheet=Sheet(stat['tab'])
        sheet.widths={1:37,2:14,3:15,4:15,5:15,6:15,7:11,8:11,9:11,10:11}
        sheet.band(1,10,'WINGMAN REVIEW  •  STUDENT FEEDBACK',STYLE_TITLE,37)
        sheet.band(2,10,stat['student']['name']+'    |    '+branch,STYLE_SUBHEAD,28)
        sheet.put(3,1,'Class',STYLE_MUTED);sheet.put(3,2,config['title'],STYLE_STUDENT)
        sheet.put(4,1,'Service rank',STYLE_MUTED);sheet.put(4,2,stat['rank'] if stat['rank'] is not None else 'Not ranked',STYLE_INTEGER)
        sheet.put(5,1,'Overall rating / 5',STYLE_MUTED);sheet.put(5,2,stat['overall'] if stat['overall'] is not None else 'Not rated',STYLE_SCORE)
        sheet.put(6,1,'Peer reviews received',STYLE_MUTED);sheet.put(6,2,len(stat['reviews']),STYLE_INTEGER)
        sheet.put(7,1,'Peer reviews possible',STYLE_MUTED);sheet.put(7,2,expected_counts.get(stat['student']['id'],0),STYLE_INTEGER)
        privacy=('Privacy: no reviewer identities, timestamps, or written feedback are included. Small-group numerical ratings may still permit inference.'
                 if not survey.get('written') else
                 'Privacy: reviewer names/IDs and timestamps are omitted. Scores and comments are unlinked, but wording may identify someone.')
        if len(stat['reviews'])<3:
            privacy+=' FEWER THAN 3 REVIEWS: anonymity is especially limited; do not share without review.'
        sheet.put(8,1,privacy,STYLE_WARNING)
        sheet.merges.append((8,1,8,10));sheet.heights[8]=43 if len(stat['reviews'])<3 else 36
        sheet.band(10,10,'CATEGORY AVERAGES',STYLE_SECTION)
        sheet.head(11,['Category','Average / 5','', '', '', '', '', '', '', ''])
        for k,(group,value) in enumerate(zip(groups,stat['groups']),12):
            sheet.put(k,1,group['short'],STYLE_BODY_BORDER)
            sheet.put(k,2,value if value is not None else '—',STYLE_SCORE)
        row=12+len(groups)+2
        sheet.band(row,10,'QUESTION-BY-QUESTION BREAKDOWN',STYLE_SECTION);row+=1
        sheet.head(row,['Competency','Average / 5','Observed','Not observed','Rated 1','Rated 2','Rated 3','Rated 4','Rated 5','']);row+=1
        for group in groups:
            sheet.band(row,10,group['name'],STYLE_SUBHEAD,23);row+=1
            for ident,title,description in group['items']:
                ratings=[review['ratings'].get(ident) for review in stat['reviews']]
                scores=[value for value in ratings if type(value) is int and 1<=value<=5]
                counts=Counter(scores)
                vals=[title,mean(scores),len(scores),sum(value=='NO' for value in ratings),*[counts[i] for i in range(1,6)]]
                for col,v in enumerate(vals,1):
                    sheet.put(row,col,v if v is not None else '—',STYLE_WRAP if col==1 else STYLE_SCORE_BORDER if col==2 else STYLE_INTEGER)
                sheet.heights[row]=29 if len(title)<48 else 40
                row+=1
        row+=2
        sheet.band(row,10,'ANONYMOUS INDIVIDUAL REVIEW SCORES',STYLE_SECTION);row+=1
        sheet.put(row,1,'Rows are anonymized and randomly ordered. Small cohorts can still permit inference.',STYLE_MUTED)
        sheet.merges.append((row,1,row,10));row+=1
        sheet.head(row,['Anonymous review','Overall / 5',*[g['short'][:20] for g in groups],'','','','']);row+=1
        shuffled=list(stat['reviews'])
        secrets.SystemRandom().shuffle(shuffled)
        for index,review in enumerate(shuffled,1):
            overall=mean(score_values([review],ids))
            cats=[mean(score_values([review],[i[0] for i in g['items']])) for g in groups]
            vals=[f'Review {index}',overall,*cats]
            for col,val in enumerate(vals,1):
                sheet.put(row,col,('—' if val is None else val),STYLE_BODY_BORDER if col==1 else STYLE_SCORE_BORDER)
            row+=1
        if not shuffled:
            sheet.put(row,1,'No peer reviews received.',STYLE_MUTED);row+=1
        if survey.get('written'):
            row+=2
            sheet.band(row,10,'ANONYMOUS WRITTEN COMMENTS',STYLE_SECTION);row+=1
            sheet.put(row,1,'Free-text comments may contain identifying clues. They have been shuffled separately from numerical ratings.',STYLE_WARNING)
            sheet.merges.append((row,1,row,10));sheet.heights[row]=34;row+=2
            for key in ('leadership','blindspot'):
                title=survey['written'][key]['title'];prompt=survey['written'][key]['prompt']
                sheet.band(row,10,title,STYLE_SUBHEAD,25);row+=1
                sheet.put(row,1,prompt,STYLE_MUTED)
                sheet.merges.append((row,1,row,10));sheet.heights[row]=28;row+=1
                comments=[text_cell(review.get(key,'').strip()) for review in stat['reviews'] if review.get(key,'').strip()]
                secrets.SystemRandom().shuffle(comments)
                if not comments:
                    sheet.put(row,1,'No written comments received.',STYLE_MUTED);row+=1
                else:
                    for comment in comments:
                        sheet.put(row,1,comment,STYLE_WRAP)
                        sheet.merges.append((row,1,row,10))
                        sheet.heights[row]=min(102,max(32,20+int(len(comment)/95)*15))
                        row+=1
                row+=2
        sheet.freeze=8
        sheets.append(sheet)
    return xlsx(sheets)

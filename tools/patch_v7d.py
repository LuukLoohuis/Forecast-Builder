"""Ronde 7, deel 4: nieuw tabblad AK-dekking per project en kwartaal (prognose, realisatie AKR, gele aanpassing, telt),
per versie dezelfde methode; RDFO volgt dit tabblad. Het oude AK-tabblad blijft als verborgen rekenblad AK_reken."""
import sys, os, re, copy
sys.path.insert(0, os.path.dirname(__file__))
from patch_ak import split, col2n, n2col, N
from patch_eenvoud import add_cf, add_hyperlink, add_dxf, get_or_make
from patch_v7c import Stijlen
from lxml import etree
L = n2col

R0, R1 = 27, 126                     # projectregels (Projectlijst 8..107, Berekening 37..136)
QC = {q: [L(6 + 4 * (q - 1) + i) for i in range(4)] for q in (1, 2, 3, 4)}   # prognose, realisatie, aanpassing, telt
HZ = 'Z'                             # AK % (telt mee)
HAKR = {q: L(col2n('AA') + q - 1) for q in (1, 2, 3, 4)}      # AA..AD geboekt per kwartaal
HVER = {q: L(col2n('AE') + q - 1) for q in (1, 2, 3, 4)}      # AE..AH versie-index prognose
HKOS = {q: L(col2n('AI') + q - 1) for q in (1, 2, 3, 4)}      # AI..AL kosten gebruikt
VNAMEN = ['Budget', 'Q1', 'Q2', 'Q3', 'Q4']


def hernoem_oud(bk):
    """'AK-dekking' -> 'AK_reken' (verborgen rekenblad) en alle verwijzingen mee."""
    if 'AK_reken' in bk.paths: return
    wb = bk.text('xl/workbook.xml')
    wb = wb.replace('<sheet name="AK-dekking" ', '<sheet name="AK_reken" ')
    wb = re.sub(r"(<definedName [^>]*>[^<]*)'AK-dekking'!", lambda m: m.group(1) + "'AK_reken'!", wb)
    wb = wb.replace("'AK-dekking'!", "'AK_reken'!")
    bk.settext('xl/workbook.xml', wb)
    bk.paths['AK_reken'] = bk.paths.pop('AK-dekking')
    for nm in list(bk.paths):
        s = bk.sheet(nm)
        for el in s.root.iter(N+'f', N+'formula', N+'formula1', N+'formula2'):
            if el.text and "'AK-dekking'!" in el.text: el.text = el.text.replace("'AK-dekking'!", "'AK_reken'!")
    for fn in [k for k in bk.data if re.match(r'xl/charts/chart\d+\.xml$', k)]:
        t = bk.text(fn)
        if "'AK-dekking'!" in t: bk.settext(fn, t.replace("'AK-dekking'!", "'AK_reken'!"))
    d = bk.text('docProps/app.xml').replace('<vt:lpstr>AK-dekking</vt:lpstr>', '<vt:lpstr>AK_reken</vt:lpstr>')
    bk.settext('docProps/app.xml', d)


def nieuw_blad(bk, sty, move_sheet):
    oud = bk.sheet('AK_reken')
    tab = oud.root.find(N+'sheetPr').find(N+'tabColor')
    kleur = tab.get('rgb') if tab is not None else 'FF14284B'
    cols = ('<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="2" width="36" customWidth="1"/>'
            '<col min="3" max="4" width="7" customWidth="1"/><col min="5" max="5" width="8" customWidth="1"/>'
            '<col min="6" max="21" width="10.5" customWidth="1"/><col min="22" max="24" width="11.5" customWidth="1"/>'
            '<col min="25" max="25" width="2" customWidth="1"/><col min="26" max="38" width="10" hidden="1" customWidth="1"/></cols>')
    xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><tabColor rgb="{kleur}"/></sheetPr><dimension ref="A1"/>'
           '<sheetViews><sheetView showGridLines="0" zoomScale="90" workbookViewId="0"><pane xSplit="5" topLeftCell="F1" activePane="topRight" state="frozen"/></sheetView></sheetViews>'
           f'<sheetFormatPr defaultRowHeight="14.4"/>{cols}<sheetData/><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>').encode()
    s = bk.add_sheet('AK-dekking', xml)
    move_sheet(bk, 'AK-dekking', 'Bandbreedte'); move_sheet(bk, 'AK_reken', 'Berekening')
    wb = bk.text('xl/workbook.xml')
    wb = re.sub(r'(<sheet name="AK_reken" sheetId="\d+")( state="\w+")?', r'\1 state="hidden"', wb)
    bk.settext('xl/workbook.xml', wb)
    t = oud.root.find(N+'sheetPr').find(N+'tabColor')
    if t is not None: t.set('rgb', 'FFA4B3BB')
    return s


def vul(bk, s, sty):
    o = bk.sheet('AK_reken')
    TIT, SUB, SEC, HDR, HDR2, TXT, PCT, NUM, NUMB, LNK, INP, LINE = (o.style('B1'), o.style('B2'), o.style('B4'), o.style('A20'), o.style('F19'),
                                                                   o.style('A30'), o.style('D30'), o.style('F30'), o.style('J30'), o.style('B3'),
                                                                   o.style('F11'), o.style('B12'))
    S = Stijlen(bk)
    nf = S.x.find(N+'cellXfs').findall(N+'xf')[int(NUM)].get('numFmtId')
    f_num = S.x.find(N+'cellXfs').findall(N+'xf')[int(NUM)].get('fontId')
    blauw = S.xf(font=int(f_num), fill=S.fill('DDEBF7'), numfmt=int(nf))
    geel_dxf = S.dxf('FFF4CC', '1F4E9A'); blauw_dxf = S.dxf('DDEBF7', '000000'); grijs_dxf = S.dxf('F3F5F9', 'A4B3BB')
    sel_dxf = S.dxf('FFE699', '14284B', True); uit_dxf = S.dxf('FFFFFF', 'A4B3BB'); oranje_dxf = S.dxf('FCD9A0', '7A4100', True)
    S.bewaar()
    BW = 21
    # ---- kop
    for c in range(2, 25): s.set(f'{L(c)}1', style=TIT)
    s.set('B1', text='AK-dekking per kwartaal', style=TIT)
    s.set('B2', is_str=True, style=SUB,
          formula=('"Versie "&Sel_Versie&" "&P_VJ&" · peildatum "&TEXT(DAY($AF$3),"00")&"-"&TEXT(MONTH($AF$3),"00")&"-"&YEAR($AF$3)&" · "'
                   '&IF(AKV_S=0,"","Q1"&IF(AKV_S>1,"–Q"&AKV_S,"")&" gerealiseerd (grootboek)")&IF(AKV_P=1,IF(AKV_S>0," + ","")&"Q"&(AKV_S+1)&" deels","")'
                   '&IF(AKV_S<4,IF(OR(AKV_S>0,AKV_P=1),", rest ","")&"prognose uit de "&Sel_Versie&"-dump","")&'
                   '" · AK = kosten ÷ "&FIXED(P_AKFactor,2)&" × AK %"'))
    s.set('B3', is_str=True, style=LNK,
          formula='"Filter deelgebied: "&IF(OR(Sel_Deelgebied="",Sel_Deelgebied="Alle"),"alle",Sel_Deelgebied)&"  (kies op Dashboard)"')
    for c, t, loc in (('F3', 'Berekening →', "'Berekening'!A1"), ('I3', 'AK-realisatie →', "'Bron_AKR'!A1"), ('L3', 'AK-percentages →', "'Bron_AK'!A1"),
                      ('O3', 'Projectlijst (AK %) →', "'Projectlijst'!I7")):
        s.set(c, text=t, style=LNK); add_hyperlink(s, c, loc, t.replace(' →', ''))
    s.set('B4', is_str=True, style=SUB,
          formula=('IF(AKR_NJaar=0,"⚠ Geen AK-realisatie (Bron_AKR) voor "&P_RJ&": gerealiseerde kwartalen tellen met de prognose.",'
                   '"Geel = aanpassen (komende kwartalen; leeg = berekende prognose) · oranje = aangepast · peildatum per versie: tabblad Versies, kolom C.")'))
    # ---- hulpcellen
    s.set('Z2', text='versie-index'); s.set('Z3', formula='IFERROR(MATCH(Sel_Versie,{"Budget","Q1","Q2","Q3","Q4"},0)-1,0)')
    s.set('AA2', text='aanpassingen actief'); s.set('AA3', formula='1')
    s.set('AB2', text='kwartalen gerealiseerd'); s.set('AB3', formula='INDEX($AD$7:$AD$11,AKV_V+1)')
    s.set('AC2', text='deels kwartaal'); s.set('AC3', formula='INDEX($AE$7:$AE$11,AKV_V+1)')
    s.set('AF2', text='peildatum'); s.set('AF3', formula='INDEX($AF$7:$AF$11,AKV_V+1)')
    s.set('AD6', text='gerealiseerd t/m'); s.set('AE6', text='deels'); s.set('AF6', text='peildatum (Versies)')
    for v in range(5):
        r = 7 + v
        s.set(f'AF{r}', formula=f'Versies!$D${6 + v}')
        s.set(f'AD{r}', formula=f'IF(YEAR(AF{r}+1)>P_RJ,4,IF(YEAR(AF{r}+1)<P_RJ,0,INT((MONTH(AF{r}+1)-1)/3)))')
        s.set(f'AE{r}', formula=f'IF(OR(AD{r}>=4,YEAR(AF{r}+1)<>P_RJ),0,IF(MOD(MONTH(AF{r}+1)-1,3)<>0,1,0))')
    bk.set_name('AKV_V', "'AK-dekking'!$Z$3"); bk.set_name('AKV_Aanp', "'AK-dekking'!$AA$3")
    bk.set_name('AKV_S', "'AK-dekking'!$AB$3"); bk.set_name('AKV_P', "'AK-dekking'!$AC$3")
    # rij 6: realisatie per kwartaal (projecten die meetellen); rij 7-11: prognose per versie en kwartaal
    for q in (1, 2, 3, 4):
        c = L(col2n('Z') + q - 1)
        s.set(f'{c}6', formula=f'SUMPRODUCT(--($C${R0}:$C${R1}="Ja"),${HAKR[q]}${R0}:${HAKR[q]}${R1})')
        for v in range(5):
            s.set(f'{c}{7 + v}', formula=f'SUMPRODUCT(${HZ}${R0}:${HZ}${R1},INDEX(Berekening!$G$37:$DG$136,0,{BW * v + 17 + q}))/P_AKFactor')
    s.set('Y6', text='real'); s.set('Y7', text='prog v0-4')
    # ---- 1. per versie (naar RDFO)
    s.set('B5', text='1. AK-dekking per versie (naar RDFO, alleen projecten)', style=SEC)
    for c in range(2, 25): s.set(f'{L(c)}6', style=HDR)
    s.set('B6', text='Versie en methode', style=HDR)
    for q in (1, 2, 3, 4): s.set(f'{QC[q][3]}6', is_str=True, formula=f'"Q{q} "&P_RJ', style=HDR)
    s.set('V6', is_str=True, formula='"Jaar "&P_RJ', style=HDR)
    for v in range(5):
        r = 7 + v
        nm = VNAMEN[v]
        s.set(f'B{r}', is_str=True, style=TXT, formula=(
            f'"{nm} · "&IF(AD{r}=0,"","Q1"&IF(AD{r}>1,"–Q"&AD{r},"")&" gerealiseerd")&IF(AE{r}=1,IF(AD{r}>0," + ","")&"Q"&(AD{r}+1)&" deels","")'
            f'&IF(AD{r}<4,IF(OR(AD{r}>0,AE{r}=1),", rest ","")&"prognose uit {nm}-dump","")&" (peildatum "&TEXT(DAY(AF{r}),"00")&"-"&TEXT(MONTH(AF{r}),"00")&"-"&YEAR(AF{r})&")"'))
        for q in (1, 2, 3, 4):
            c = L(col2n('Z') + q - 1); T = QC[q][3]
            waarde = (f'IF({q}<=$AD${r},IF(AKR_NJaar>0,${c}$6,${c}${7 + q - 1}),IF(AND({q}=$AD${r}+1,$AE${r}=1),${c}$6+${c}${r},${c}${r}))'
                      if True else '')
            s.set(f'{T}{r}', style=NUM, formula=f'IF(Berekening!$P${5 + v}=0,"–",IF(AKV_V={v},{T}$24,{waarde}))')
        s.set(f'V{r}', style=NUMB, formula=f'IF(ISNUMBER(I{r}),N(I{r})+N(M{r})+N(Q{r})+N(U{r}),"–")')
    add_cf(s, 'B7:X11', 'ROW()-7=AKV_V', sel_dxf, prio=1)
    # ---- 2. rekenvoorbeeld
    s.set('B13', text='2. Rekenvoorbeeld voor project:', style=SEC)
    for c in range(6, 14): s.set(f'{L(c)}13', style=INP)
    mc = get_or_make(s, 'mergeCells'); etree.SubElement(mc, N+'mergeCell', ref='F13:M13'); mc.set('count', str(len(mc)))
    dvs = get_or_make(s, 'dataValidations')
    dv = etree.SubElement(dvs, N+'dataValidation', type='list', allowBlank='1', sqref='F13'); etree.SubElement(dv, N+'formula1').text = f'$B${R0}:$B${R1}'
    s.set('N13', text='← kies een project', style=LNK)
    s.set('Z13', formula=f'IF($F$13="",0,IFERROR(MATCH($F$13,$B${R0}:$B${R1},0),0))')
    ix = '$Z$13'
    col = lambda c: f'${c}${R0}:${c}${R1}'
    s.set('B14', is_str=True, style=LINE, formula=(
        f'IF({ix}=0,"Kies hierboven een project.","AK %: "&FIXED(N(INDEX({col("D")},{ix}))*100,1)&"% · bron: "&'
        f'IF(INDEX({col("E")},{ix})="eigen","eigen percentage (Projectlijst, kolom I)",IF(INDEX({col("E")},{ix})="SAP","AK-percentages (Bron_AK)",'
        f'"ontbreekt: vul AK % in op de Projectlijst (kolom I)"))&" · AK-factor "&FIXED(P_AKFactor,2)&'
        f'IF(INDEX({col("C")},{ix})<>"Ja"," · telt niet mee voor AK (Projectlijst: soort, filter of AK-dekking = Nee)",""))'))
    for q in (1, 2, 3, 4):
        P, Rr, A, T = QC[q]
        vq = f'INDEX({col(HVER[q])},{ix})'
        letter = f'INDEX(Berekening!$G$24:$DG$24,{BW}*{vq}+{17 + q})'
        real = (f'IF(OR({q}<=AKV_S,AND({q}=AKV_S+1,AKV_P=1))," · realisatie AKR € "&FIXED(N(INDEX({col(HAKR[q])},{ix})),0)&" ("&COUNTIFS(AKR_WBS,INDEX({col("A")},{ix}),AKR_Jaar,P_RJ,AKR_Kw,{q})'
                f'&IF(COUNTIFS(AKR_WBS,INDEX({col("A")},{ix}),AKR_Jaar,P_RJ,AKR_Kw,{q})=1," boeking)"," boekingen)"),"")')
        aanp = f'IF(AND({q}>AKV_S,INDEX({col(A)},{ix})<>"")," · aangepast € "&FIXED(N(INDEX({col(A)},{ix})),0),"")'
        stat = f'IF({q}<=AKV_S,"gerealiseerd",IF(AND({q}=AKV_S+1,AKV_P=1),"deels gerealiseerd (geboekt + prognose rest)","prognose"))'
        s.set(f'B{14 + q}', is_str=True, style=LINE, formula=(
            f'IF({ix}=0,"","Q{q} · "&{stat}&" · prognose uit "&INDEX({{"Budget","Q1","Q2","Q3","Q4"}},{vq}+1)&"-dump: Kosten "&P_RJ&"-Q{q} (kolom "&{letter}&") € "'
            f'&FIXED(N(INDEX({col(HKOS[q])},{ix})),0)&" ÷ "&FIXED(P_AKFactor,2)&" × "&FIXED(N(INDEX({col(HZ)},{ix}))*100,1)&"% = € "&FIXED(N(INDEX({col(P)},{ix})),0)'
            f'&{real}&{aanp}&" → telt € "&FIXED(N(INDEX({col(T)},{ix})),0))'))
    s.set('B19', is_str=True, style=LINE, formula=(
        f'IF({ix}=0,"","Jaar "&P_RJ&": € "&FIXED(N(INDEX({col("V")},{ix})),0)&" · budget € "&FIXED(N(INDEX({col("W")},{ix})),0)'
        f'&" (Kosten "&P_RJ&"-Q1 t/m Q4 uit de Budget-dump ÷ "&FIXED(P_AKFactor,2)&" × AK %) · verschil € "&FIXED(N(INDEX({col("X")},{ix})),0))'))
    # ---- 3. per project
    s.set('B21', is_str=True, formula='"3. Per project · versie "&Sel_Versie&" "&P_VJ', style=SEC)
    for c in range(1, 25): s.set(f'{L(c)}22', style=HDR2); s.set(f'{L(c)}23', style=HDR)
    for q in (1, 2, 3, 4):
        s.set(f'{QC[q][0]}22', is_str=True, style=HDR2, formula=f'"Q{q} "&P_RJ&" · "&IF({q}<=AKV_S,"gerealiseerd",IF(AND({q}=AKV_S+1,AKV_P=1),"deels gerealiseerd","prognose"))')
        for c, t in zip(QC[q], ['Prognose', 'Realisatie\n(AKR)', 'Aanpassing\n(geel)', 'Telt']):
            s.set(f'{c}23', text=t, style=HDR)
    s.set('V22', text='Jaar', style=HDR2)
    for c, t in zip('ABCDE', ['WBS-element', 'Project', 'AK mee', 'AK %', 'Bron AK %']): s.set(f'{c}23', text=t, style=HDR)
    for c, t in zip('VWX', [f'Jaar (telt)', 'Budget', 'Verschil']): s.set(f'{c}23', text=t, style=HDR)
    s.set('B24', text='Totaal projecten (naar RDFO)', style=NUMB)
    s.set('B25', text='Geboekt zonder (bekend) project · niet in RDFO', style=TXT)
    s.set('B26', text='Verschil realisatie − prognose', style=TXT)
    for q in (1, 2, 3, 4):
        P, Rr, A, T = QC[q]
        for c in (P, Rr, A, T): s.set(f'{c}24', style=NUMB, formula=f'SUM({c}{R0}:{c}{R1})')
        s.set(f'{Rr}25', style=NUM, formula=f'IF(OR({q}<=AKV_S,AND({q}=AKV_S+1,AKV_P=1)),SUMIFS(AKR_Bedrag,AKR_Jaar,P_RJ,AKR_Bekend,0,AKR_Kw,{q}),"")')
        s.set(f'{Rr}26', style=NUM, formula=f'IF(AND({q}<=AKV_S,AKR_NJaar>0),{Rr}24-{P}24,"")')
    for c in 'VWX': s.set(f'{c}24', style=NUMB, formula=f'SUM({c}{R0}:{c}{R1})')
    for i in range(R1 - R0 + 1):
        r = R0 + i; q = 8 + i; br = 37 + i; iv = q + 23
        s.set(f'A{r}', is_str=True, style=TXT, formula=f'IF(Projectlijst!$A{q}="","",Projectlijst!$A{q})')
        s.set(f'B{r}', is_str=True, style=TXT, formula=f'IF($A{r}="","",Projectlijst!$B{q})')
        s.set(f'C{r}', is_str=True, style=TXT, formula=f'IF($A{r}="","",IF(OR(Projectlijst!$AN{q}<>"Ja",Projectlijst!$G{q}="Nee"),"Nee","Ja"))')
        s.set(f'D{r}', style=PCT, formula=f'IF($C{r}<>"Ja","",IF(Projectlijst!$I{q}<>"",Projectlijst!$I{q},IF(Invoer!$V{iv}<>"",Invoer!$V{iv},"")))')
        s.set(f'E{r}', is_str=True, style=TXT, formula=f'IF($C{r}<>"Ja","",IF(Projectlijst!$I{q}<>"","eigen",IF(Invoer!$V{iv}<>"","SAP","ontbreekt")))')
        s.set(f'{HZ}{r}', formula=f'IF($C{r}="Ja",N($D{r}),0)')
        for k in (1, 2, 3, 4):
            P, Rr, A, T = QC[k]
            s.set(f'{HAKR[k]}{r}', formula=f'IF($A{r}="",0,SUMIFS(AKR_Bedrag,AKR_WBS,$A{r},AKR_Jaar,P_RJ,AKR_Kw,{k}))')
            s.set(f'{HVER[k]}{r}', formula=f'IF({k}<=AKV_S,{k}-1,AKV_V)')
            s.set(f'{HKOS[k]}{r}', formula=f'N(INDEX(Berekening!$G${br}:$DG${br},{BW}*{HVER[k]}{r}+{17 + k}))')
            s.set(f'{P}{r}', style=NUM, formula=f'IF($C{r}<>"Ja","",{HKOS[k]}{r}/P_AKFactor*${HZ}{r})')
            s.set(f'{Rr}{r}', style=NUM, formula=f'IF(OR($C{r}<>"Ja",AND({k}>AKV_S,NOT(AND({k}=AKV_S+1,AKV_P=1)))),"",IF(AKR_NJaar>0,{HAKR[k]}{r},"–"))')
            el = s.cell(f'{A}{r}'); el.set('s', NUM)
            s.set(f'{T}{r}', style=NUMB, formula=(f'IF($C{r}<>"Ja","",IF({k}<=AKV_S,IF(AKR_NJaar>0,{HAKR[k]}{r},{P}{r}),'
                                                  f'IF(AND({k}=AKV_S+1,AKV_P=1),N({HAKR[k]}{r})+IF({A}{r}<>"",N({A}{r}),{P}{r}),IF({A}{r}<>"",N({A}{r}),{P}{r}))))'))
        s.set(f'V{r}', style=NUMB, formula=f'IF($C{r}<>"Ja","",N(I{r})+N(M{r})+N(Q{r})+N(U{r}))')
        s.set(f'W{r}', style=NUM, formula=(f'IF($C{r}<>"Ja","",(N(INDEX(Berekening!$G${br}:$DG${br},18))+N(INDEX(Berekening!$G${br}:$DG${br},19))'
                                           f'+N(INDEX(Berekening!$G${br}:$DG${br},20))+N(INDEX(Berekening!$G${br}:$DG${br},21)))/P_AKFactor*${HZ}{r})'))
        s.set(f'X{r}', style=NUM, formula=f'IF(AND(ISNUMBER(V{r}),ISNUMBER(W{r})),V{r}-W{r},"")')
    for k in (1, 2, 3, 4):
        P, Rr, A, T = QC[k]
        add_cf(s, f'{A}{R0}:{A}{R1}', f'AND($C{R0}="Ja",{k}>AKV_S)', geel_dxf, prio=2)
        add_cf(s, f'{A}{R0}:{A}{R1}', f'AND($C{R0}="Ja",{k}<=AKV_S)', grijs_dxf, prio=3)
        add_cf(s, f'{Rr}{R0}:{Rr}{R1}', f'AND($C{R0}="Ja",OR({k}<=AKV_S,AND({k}=AKV_S+1,AKV_P=1)))', blauw_dxf, prio=4)
        add_cf(s, f'{T}{R0}:{T}{R1}', f'AND($C{R0}="Ja",{k}>AKV_S,{A}{R0}<>"")', oranje_dxf, prio=1)
        d = etree.SubElement(dvs, N+'dataValidation', type='decimal', operator='between', allowBlank='1', showInputMessage='1',
                             promptTitle='Aanpassing AK', prompt='Eigen AK-prognose voor dit kwartaal (EUR). Leeg = berekende prognose. Telt alleen voor komende kwartalen.',
                             sqref=f'{A}{R0}:{A}{R1}')
        etree.SubElement(d, N+'formula1').text = '-1000000000'; etree.SubElement(d, N+'formula2').text = '1000000000'
    add_cf(s, f'A{R0}:X{R1}', f'$C{R0}="Nee"', uit_dxf, prio=5)
    dvs.set('count', str(len(dvs)))
    s.root.find(N+'dimension').set('ref', f'A1:AL{R1}')
    return QC


def koppel(bk):
    """RDFO (CALC_Versies), Versies en Outlook lezen de AK-dekking van het nieuwe tabblad."""
    c = bk.sheet('CALC_Versies')
    for v in range(5):
        r = 5 + v; vr = 6 + v
        c.set(f'AB{r}', style=c.style(f'AB{r}'), formula=(
            f'IF(AND(ISNUMBER(Versies!$K${vr}),Versies!$F${vr}=P_VJ,Sel_Doeljaar=P_VJ),Versies!$K${vr},'
            f'IF(COUNTIFS(A_Doel,Sel_Doeljaar,A_VJ,P_VJ,A_Versie,$A{r},A_Rubriek,"AK-dekking",A_Soort,"FY",A_TeltVast,1)>0,'
            f'SUMIFS(A_Waarde,A_Doel,Sel_Doeljaar,A_VJ,P_VJ,A_Versie,$A{r},A_Rubriek,"AK-dekking",A_Soort,"FY",A_TeltVast,1),'
            f"IF(Sel_Doeljaar<>P_RJ,\"–\",'AK-dekking'!$V${7 + v})))"))
        last = L(col2n('Z') + v - 1) if v > 0 else None
        c.set(f'AJ{r}', style=c.style(f'AJ{r}'), formula=('"n.v.t."' if v == 0 else
              (f"IF(Berekening!$P${5 + v}=0,\"–\",SUMPRODUCT('AK-dekking'!$Z$6:$AC$6*((COLUMN('AK-dekking'!$Z$6:$AC$6)-COLUMN('AK-dekking'!$Z$6)+1)"
               f"<='AK-dekking'!$AD${7 + v}+'AK-dekking'!$AE${7 + v})))")))
    c.set('AB10', style=c.style('AB10'), formula="INDEX('AK-dekking'!$V$7:$V$11,P_UploadIdx)")
    vs = bk.sheet('Versies')
    for v in range(5):
        r = 6 + v
        vs.set(f'N{r}', style=vs.style(f'N{r}'), formula=f"IF(VERSIE_REKEN!$CE${r}=0,\"\",'AK-dekking'!$V${7 + v})")
    w = bk.sheet('VERW_Project')
    for r in range(6, 106):
        w.set(f'EF{r}', style=w.style(f'EF{r}'), formula=(f"IFERROR(IF(INDEX('AK-dekking'!$V${R0}:$V${R1},MATCH($A{r},'AK-dekking'!$A${R0}:$A${R1},0))=\"\",\"\","
                                                         f"INDEX('AK-dekking'!$V${R0}:$V${R1},MATCH($A{r},'AK-dekking'!$A${R0}:$A${R1},0))),\"\")"))
    rd = bk.sheet('RDFO')
    rd.set('S18', text="Tabblad AK-dekking: gerealiseerde kwartalen uit AK-realisatie (grootboek), komende kwartalen kosten ÷ factor × AK % (incl. gele aanpassingen).",
           style=rd.style('S18'))


def ak_dekking(bk, sty, move_sheet):
    kwartaal_dashboard(bk)
    ak_percentages(bk)
    hernoem_oud(bk)
    s = nieuw_blad(bk, sty, move_sheet)
    vul(bk, s, sty)
    koppel(bk)


def ak_percentages(bk):
    """AK-percentagedump in twee vormen: kolom 'AK %' als fractie (0,06) of 'Prcntage' in procenten (6,00), met of
    zonder kolom 'Dekking soort' (dan alleen regels met soort AK). Meerdere regels per WBS = gemiddelde."""
    inv = bk.sheet('Invoer'); st = inv.style('X28')
    inv.set('W28', style=st, formula='IFERROR(MATCH("*WBS?element*",Bron_AK!$1:$1,0),0)')
    inv.set('X28', style=st, formula=('IFERROR(MATCH("AK %*",Bron_AK!$1:$1,0),IFERROR(MATCH("Prcntage*",Bron_AK!$1:$1,0),'
                                      'IFERROR(MATCH("*ercentage*",Bron_AK!$1:$1,0),0)))'))
    inv.set('Y28', style=st, formula='IF(X28=0,1,IF(MAX(INDEX(Bron_AK!$A$2:$Z$3000,0,X28))>1,100,1))')
    inv.set('Z28', style=st, formula='IFERROR(MATCH("Dekking*",Bron_AK!$1:$1,0),0)')
    bk.set_name('AK_PctDeler', 'Invoer!$Y$28'); bk.set_name('AK_KolSoort', 'Invoer!$Z$28')
    pat = re.compile(r'IFERROR\(INDEX\(Bron_AK!\$A\$2:\$Z\$3000,MATCH\((\$?[A-Z]+\$?\d+),INDEX\(Bron_AK!\$A\$2:\$Z\$3000,0,AK_KolWBS\),0\),AK_KolPct\),""\)')
    B = 'Bron_AK!$A$2:$Z$3000'
    def nieuw(m):
        w = m.group(1)
        return (f'IFERROR(IF(AK_KolSoort>0,AVERAGEIFS(INDEX({B},0,AK_KolPct),INDEX({B},0,AK_KolWBS),{w},INDEX({B},0,AK_KolSoort),"AK"),'
                f'AVERAGEIFS(INDEX({B},0,AK_KolPct),INDEX({B},0,AK_KolWBS),{w}))/AK_PctDeler,"")')
    n = 0
    for nm in ('Invoer', 'VERSIE_REKEN'):
        s = bk.sheet(nm)
        for row in s.rows.values():
            for c in row.findall(N+'c'):
                f = c.find(N+'f')
                if f is not None and f.text and 'AK_KolPct' in f.text:
                    t = pat.sub(nieuw, f.text)
                    if t != f.text: f.text = t; n += 1
    print('  AK %-formules aangepast:', n)


def kwartaal_dashboard(bk):
    """Het kwartaal kies je alleen op het Dashboard; Invoer 'Versie van de upload' volgt het Dashboard.
    De peildatum van de gekozen versie = de peildatum op Invoer (tenzij op Versies kolom C een eigen datum staat)."""
    inv = bk.sheet('Invoer'); d = bk.sheet('Dashboard')
    el = inv.cell('D14'); v = el.find(N+'v'); t = el.find(N+'is')
    huidig = (''.join(t.itertext()) if t is not None else None)
    if huidig is None and v is not None:
        sst = [''.join(si.itertext()) for si in etree.fromstring(bk.data['xl/sharedStrings.xml'])]
        huidig = sst[int(v.text)] if el.get('t') == 's' else v.text
    if el.find(N+'f') is None:
        d.set('E5', text=huidig or 'Q3', style=d.style('E5'))
    d.set('E4', text='Kwartaal (kies hier)', style=d.style('E4'))
    inv.set('C14', text='Versie van de upload (= kwartaal op het Dashboard)', style=inv.style('C14'))
    inv.set('D14', formula='Dashboard!$E$5', is_str=True, style=inv.style('D11'))
    inv.set('E14', text='Volgt het kwartaal dat je op het Dashboard kiest (Budget, Q1 … Q4). Bepaalt welk tabblad de huidige cijfers levert.',
            style=inv.style('E14'))
    inv.set('F14', is_str=True, style=inv.style('F14'),
            formula='IF(OR(D14="Budget",D14="Q1",D14="Q2",D14="Q3",D14="Q4"),"✔ volgt Dashboard","⚠ kies het kwartaal op het Dashboard")')
    for dv in list(inv.root.iter(N+'dataValidation')):
        if dv.get('sqref') == 'D14': dv.getparent().remove(dv)
    vs = bk.sheet('Versies')
    for k in range(1, 5):
        r = 6 + k
        vs.set(f'D{r}', style=vs.style(f'D{r}'), formula=f'IF(ISNUMBER(C{r}),C{r},IF($B{r}=Invoer!$D$14,P_Peildatum,DATE(P_VJ,{3 * k + 1},0)))')
    st = bk.sheet('Start')
    st.set('C17', style=st.style('C17'), text='Controleer de peildatum en de instellingen. Kolom Status zegt wat ontbreekt.')
    st.set('C18', style=st.style('C18'), text='Dashboard: kies het kwartaal (bijv. Q3) en eventueel een deelgebied. Omzet en OPR staan op het grijze tabblad Berekening; elk rapport linkt ernaar.')
    st.set('E12', is_str=True, style=st.style('E12'), formula='"Gaat naar het tabblad "&P_UploadVersie&" ZPMW03 (het kwartaal op het Dashboard)."')

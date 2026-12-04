"""Alles testen met data, in één commando (exit-code 0 = alles goed).

    python tools/test_alles.py                 bouwen + alle tests op het demo-FO
    python tools/test_alles.py --geen-bouw     de bestaande bestanden in output/ testen
    python tools/test_alles.py --fo FO.xlsx    daarnaast een eigen (echt) oud FO omzetten en vergelijken (blijft lokaal)

Tests
  1  controleer.py op het demo: geen foutwaarden, de cashflow gelijk aan het oude FO (op de 4 bekende kosten-
     verschillen van samen €9 na), alle controles op Start OK
  2  geen kringverwijzingen in het sjabloon (kringen.py)
  3  de macro Oud FO inlezen (VBA, in LibreOffice) op het lege sjabloon: cashflow gelijk aan het oude FO en per periode
     gelijk aan de Python-omzetting (pariteit)
  4  de macro Nieuw kwartaal starten (NieuwKwartaalUitvoeren): vorige prognose = de cashflow van daarvoor,
     FO - vorig = het oude FO - huidig, FO - huidig en FO - actuals leeg
  5  scenario's met data op het demo: kans grondtermijn 50% (netto 0), parkeren naar rato van de bouwtermijnen,
     Voorstel met een zelf ingevuld kwartaal, verkoop vóór de exportdatum telt niet, overlappende sleutels per type
  6  PowerPoint-sjabloon: elke vorm die de macro vult staat erin

LibreOffice (soffice) en de Python-module uno zijn nodig. Excel zelf wordt niet getest: daar is geen Excel voor.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, 'tools'))
import controleer  # noqa: E402
import standaard_fo as S  # noqa: E402

OUT = os.path.join(ROOT, 'output')
SJABLOON = os.path.join(OUT, 'FO_werkbestand_sjabloon.xlsm')
DEMO_WB = os.path.join(OUT, 'FO_Parkzoom_werkbestand.xlsm')
PPTX = os.path.join(OUT, 'Kwartaal_Template_cashflow_v22.pptx')
uitslag = []


def ok(naam, goed, detail=''):
    uitslag.append((naam, bool(goed), detail))
    print('  %s  %s%s' % ('OK  ' if goed else 'FOUT', naam, ('  · ' + detail) if detail else ''))


def run(cmd, timeout=1800):
    p = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, timeout=timeout)
    return p.returncode, p.stdout + p.stderr


# ---- LibreOffice ---------------------------------------------------------------------------------------
class LO:
    def __init__(self):
        self.tmp = tempfile.mkdtemp(prefix='lo_test_')
        self.pipe = 'fotest%d' % os.getpid()
        self.proc = subprocess.Popen(['soffice', '--headless', '--invisible', '--norestore', '--nologo',
                                      '-env:UserInstallation=file://%s/prof' % self.tmp,
                                      '--accept=pipe,name=%s;urp;' % self.pipe],
                                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        import uno
        local = uno.getComponentContext()
        res = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        for _ in range(120):
            try:
                ctx = res.resolve('uno:pipe,name=%s;urp;StarOffice.ComponentContext' % self.pipe)
                break
            except Exception:
                time.sleep(1)
        else:
            raise RuntimeError('LibreOffice start niet')
        self.desk = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)

    @staticmethod
    def pv(n, v):
        from com.sun.star.beans import PropertyValue
        p = PropertyValue()
        p.Name, p.Value = n, v
        return p

    def open(self, pad, macros=False):
        import uno
        props = [self.pv('Hidden', True)] + ([self.pv('MacroExecutionMode', 4)] if macros else [])
        return self.desk.loadComponentFromURL(uno.systemPathToFileUrl(pad), '_blank', 0, tuple(props))

    def macro(self, doc, naam, args=()):
        sp = doc.getScriptProvider()
        s = sp.getScript('vnd.sun.star.script:VBAProject.FOWerkbestand.%s?language=Basic&location=document' % naam)
        return s.invoke(tuple(args), (), ())[0]

    def stop(self):
        try:
            self.desk.terminate()
        except Exception:
            pass
        try:
            self.proc.wait(20)
        except Exception:
            self.proc.kill()
        shutil.rmtree(self.tmp, ignore_errors=True)


def jaren_als_getal(doc):
    """LibreOffice ziet een jaartal als tekst in SUMIFS niet als getal (Excel wel): zoals in controleer.testkopie"""
    a = doc.Sheets.getByName('FO - actuals')
    for r in range(1, 7000):
        c = a.getCellByPosition(15, r)
        t = c.getString().strip()
        if t.isdigit() and c.getType().value == 'TEXT':
            c.setValue(float(t))


def vba_lint(tekst):
    """fouten die LibreOffice Basic niet ziet maar Excel wel: toewijzing aan een andere functie in een functie; Sub/Function
    zonder bijpassende End"""
    regels = tekst.replace('\r\n', '\n').split('\n')
    fout = []
    func = set(m.group(1).lower() for m in re.finditer(r'^(?:Public |Private |Friend )?(?:Static )?Function (\w+)', tekst, re.M | re.I))
    huidig, soort = None, None
    for nr, r in enumerate(regels, 1):
        code = re.sub(r"'.*$", '', re.sub(r'"[^"]*"', '""', r)).strip()
        m = re.match(r'^(?:Public |Private |Friend )?(?:Static )?(Sub|Function|Property (?:Get|Let|Set)) (\w+)', code, re.I)
        if m:
            if huidig:
                fout.append('%d: %s %s begint voordat %s klaar is' % (nr, m.group(1), m.group(2), huidig))
            soort, huidig = m.group(1).split()[0].lower(), m.group(2)
            continue
        m = re.match(r'^End (Sub|Function|Property)\b', code, re.I)
        if m:
            if not huidig or m.group(1).lower() != soort:
                fout.append('%d: End %s zonder bijpassend begin' % (nr, m.group(1)))
            huidig = soort = None
            continue
        if huidig:
            for deel in code.split(':'):
                deel = re.sub(r'^.*\bThen\b\s*', '', deel.strip(), flags=re.I) if re.search(r'\bThen\b\s*\S', deel, re.I) else deel.strip()
                deel = re.sub(r'^Else\s+', '', deel, flags=re.I)
                a = re.match(r'^(\w+)\s*=(?!=)', deel)
                if a and a.group(1).lower() in func and a.group(1).lower() != huidig.lower():
                    fout.append('%d: in %s een toewijzing aan functie %s' % (nr, huidig, a.group(1)))
    if huidig:
        fout.append('einde bestand: %s niet afgesloten' % huidig)
    # een lokale variabele gebruikt vóór de Dim-regel: Excel (Option Explicit) compileert de module dan niet
    gebruikt = None
    for nr, r in enumerate(regels, 1):
        code = re.sub(r"'.*$", '', re.sub(r'"[^"]*"', '""', r))
        if re.match(r'\s*(?:Public |Private |Friend )?(?:Static )?(?:Sub|Function|Property \w+) ', code, re.I):
            gebruikt = {}
            continue
        if gebruikt is None:
            continue
        m = re.match(r'\s*Dim\s+(.*)', code, re.I)
        if m:
            for d in re.findall(r'(?:^|,)\s*(\w+)', m.group(1)):
                if d.lower() in gebruikt:
                    fout.append('%d: %s gebruikt op regel %d, vóór de Dim' % (nr, d, gebruikt[d.lower()]))
        else:
            for w in re.findall(r'\b([A-Za-z_]\w*)\b', code):
                gebruikt.setdefault(w.lower(), nr)
    return fout


def waarde(sh, ref):
    return sh.getCellRangeByName(ref).getValue()


def tekst(sh, ref):
    return sh.getCellRangeByName(ref).getString()


def invoer_rijen(doc):
    inv = doc.Sheets.getByName('Invoer')
    return {(inv.getCellByPosition(1, r).getString(), inv.getCellByPosition(2, r).getString()):
            (inv.getCellByPosition(3, r).getValue(), inv.getCellByPosition(5, r).getValue(), inv.getCellByPosition(8, r).getValue())
            for r in range(7, 52) if inv.getCellByPosition(1, r).getString()}


# ---- tests ----------------------------------------------------------------------------------------------
def t_controleer(werkbestand, fo, naam, max_kosten_verschillen, streng=True, toegestaan=()):
    code, uit = run([sys.executable, 'tools/controleer.py', werkbestand] + (['--fo', fo] if fo else []))
    fout = re.search(r'Foutwaarden \(#\.\.\.\): (\d+)', uit)
    ok('%s: geen foutwaarden' % naam, fout and fout.group(1) == '0')
    m = re.search(r'Invoer, (\d+) periodes: (gelijk|(\d+) verschillen)', uit)
    omzet = re.findall(r'VERSCHIL \S+ omzet', uit)
    n = 0 if not m or m.group(2) == 'gelijk' else int(m.group(3))
    ok('%s: cashflow gelijk aan het oude FO' % naam, m and not omzet and n <= max_kosten_verschillen,
       m.group(0) if m else 'geen vergelijking')
    start = uit.split('Controles op tab Start')[-1]
    fouten = [re.sub(r'\s{2,}', ' ', l.strip()) for l in start.splitlines() if re.search(r'\s(FOUT)\s*$', l)
              and not l.strip().startswith(tuple(toegestaan))]
    if streng:
        ok('%s: geen FOUT in de controles op Start' % naam, not fouten, '; '.join(fouten)[:200])
    else:                       # een eigen FO: de controles op Start zijn bevindingen over dat FO, geen testfout
        print('  INFO  %s: controles op Start: %s' % (naam, '; '.join(fouten) if fouten else 'alles OK'))


def t_kringen():
    code, uit = run([sys.executable, 'tools/kringen.py', SJABLOON])
    m = re.search(r'kringen op celniveau: (\d+)', uit)
    ok('sjabloon: geen kringverwijzingen', m and m.group(1) == '0', m.group(0) if m else uit[-200:])


def t_vba(lo, fo, naam, python_doc=None):
    kopie = os.path.join(lo.tmp, 'vba_%s.xlsm' % re.sub(r'\W', '', naam))
    controleer.testkopie(SJABLOON, kopie)
    doc = lo.open(kopie, macros=True)
    try:
        lo.macro(doc, 'OudFOOmzettenTest', (fo,))
    except Exception as e:
        ok('%s: Oud FO inlezen (VBA) draait' % naam, False, str(e)[:200])
        return doc
    jaren_als_getal(doc)
    doc.calculateAll()
    uit = os.path.join(lo.tmp, 'vba_%s.xlsx' % re.sub(r'\W', '', naam))
    import uno
    doc.storeToURL(uno.systemPathToFileUrl(uit), (lo.pv('FilterName', 'Calc MS Excel 2007 XML'),))
    import openpyxl
    wb = openpyxl.load_workbook(uit, data_only=True)
    import io
    import contextlib
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        n = controleer.vergelijk_cashflow(wb, fo, 0)
    omzet = 'omzet' in buf.getvalue()
    ok('%s: Oud FO inlezen (VBA) → cashflow gelijk aan het oude FO' % naam, not omzet and n <= (4 if python_doc else 0),
       buf.getvalue().strip().splitlines()[-1] if buf.getvalue().strip() else '')
    if python_doc is not None:
        a, b = invoer_rijen(doc), invoer_rijen(python_doc)
        verschil = [k for k in set(a) | set(b) if k not in a or k not in b or any(abs(x - y) > 1 for x, y in zip(a[k], b[k]))]
        ok('%s: VBA-omzetting = Python-omzetting (kosten, omzet, cashflow per periode)' % naam, not verschil,
           '%d periodes vergeleken' % len(a) + (', verschil in %s' % sorted(verschil)[:4] if verschil else ''))
    return doc


def t_nieuw_kwartaal(lo, doc):
    inv_voor = invoer_rijen(doc)
    h = doc.Sheets.getByName('FO - huidig')
    inhoud = lambda ws: [(lambda c: round(c.getValue(), 6) if c.getType().value == 'VALUE' else c.getString().strip())(
        ws.getCellByPosition(c, r)) for r in range(16, 60) for c in range(0, 21)]
    huidig_voor = inhoud(h)
    try:
        n = lo.macro(doc, 'NieuwKwartaalUitvoeren')
    except Exception as e:
        ok('Nieuw kwartaal starten draait', False, str(e)[:200])
        return
    doc.calculateAll()
    v = doc.Sheets.getByName('CF vorig en huidig')
    bewaard = {(v.getCellByPosition(1, r).getString(), v.getCellByPosition(2, r).getString()): v.getCellByPosition(6, r).getValue()
               for r in range(7, 67) if v.getCellByPosition(1, r).getString()}
    goed = all(abs(bewaard.get(k, 1e99) - x[2]) < 0.01 for k, x in inv_voor.items())
    ok('Nieuw kwartaal: vorige prognose = de cashflow van daarvoor', goed and n, '%s periodes bewaard' % n)
    fv = doc.Sheets.getByName('FO - vorig')
    vorig_na = inhoud(fv)
    afwijk = [i for i, (x, y) in enumerate(zip(vorig_na, huidig_voor)) if x != y and str(x) != str(y)]
    ok('Nieuw kwartaal: FO - vorig = het oude FO - huidig', not afwijk,
       '' if not afwijk else '%d cellen anders, bv. %s: %r ↔ %r' % (
           len(afwijk), '%s%d' % (S.L(afwijk[0] % 21 + 1), afwijk[0] // 21 + 17), huidig_voor[afwijk[0]], vorig_na[afwijk[0]]))
    leeg = doc.Sheets.getByName('FO - huidig').getCellByPosition(8, 20).getString() == '' and \
        doc.Sheets.getByName('FO - actuals').getCellByPosition(0, 1).getString() == ''
    ok('Nieuw kwartaal: FO - huidig en FO - actuals leeg voor de nieuwe exports', leeg)


def t_start_driehoekjes():
    """Start rij 8: geen groene driehoekjes (ignoredErrors op de juiste plek in de werkblad-XML)"""
    from xlsxpkg import Package, SHEET_ORDER
    from lxml import etree
    pkg = Package(SJABLOON)
    t = pkg.x(pkg.sheet_part('Start'))
    namen = [etree.QName(c).localname for c in t]
    ie = [c for c in t if etree.QName(c).localname == 'ignoredErrors']
    volgorde = [SHEET_ORDER.index(n) for n in namen if n in SHEET_ORDER]
    ok('Start rij 8: geen groene driehoekjes (ignoredErrors, in schemavolgorde)',
       ie and 'C8' in ie[0][0].get('sqref', '') and volgorde == sorted(volgorde), ' '.join(namen))


def t_daeb100(doc, vba_doc=None):
    """Start D6 = 100% DAEB: fee gelijk verdeeld van start bouw t/m oplevering, controles n.v.t., tabbladen verborgen"""
    st, o = doc.Sheets.getByName('Start'), doc.Sheets.getByName('CF - opbrengsten')
    st.getCellRangeByName('D6').setString('100% DAEB')
    r1 = S.DAEB_KOP - 3
    o.getCellRangeByName('C%d' % r1).setString('AK fee')
    o.getCellRangeByName('E%d' % r1).setValue(1200000)
    o.getCellRangeByName('D%d' % r1).setString('gelijk verdeeld')
    doc.calculateAll()
    sb, op = waarde(st, 'F7'), waarde(st, 'F9')
    jaar = waarde(o, 'D3')
    per = [waarde(o, '%s%d' % (c, S.DAEB_TOT)) for c in S.QCOLS]
    idx = [jaar * 4 + 1 + i for i in range(len(S.QCOLS))]
    binnen = [v for v, q in zip(per, idx) if sb <= q <= op]
    buiten = [v for v, q in zip(per, idx) if not sb <= q <= op]
    ok('100% DAEB: fee gelijk verdeeld van start bouw t/m oplevering (totaal = fee)',
       sb > 0 and op >= sb and abs(sum(per) - 1200000) < 1 and len(set(round(v) for v in binnen)) == 1 and not any(buiten),
       'start %s, oplevering %s, totaal %.0f, per kwartaal %.0f' % (sb, op, sum(per), binnen[0] if binnen else 0))
    nvt = [tekst(st, 'B%d' % r) for r in range(31, 50) if tekst(st, 'C%d' % r).startswith('n.v.t.')]
    fout = [tekst(st, 'B%d' % r) for r in range(31, 50) if tekst(st, 'D%d' % r) == 'FOUT']
    ok('100% DAEB: controles prijslijst, aansluiting en verkoop n.v.t., geen FOUT daarvoor',
       len(nvt) >= 5 and not fout, '%d n.v.t.; FOUT: %s' % (len(nvt), fout))
    # handmatig ingevulde fees zonder totaal (E leeg): componenten tellen, termijnen gevuld; cashflow = blok (ook bij
    # een negatieve SAP-PEW); regel zonder naam met bedrag -> rode melding
    o.getCellRangeByName('D%d' % r1).setString('handmatig')
    o.getCellRangeByName('E%d' % r1).setString('')
    o.getCellRangeByName('C%d' % r1).setString('AK')
    o.getCellRangeByName('C%d' % (r1 + 1)).setString('Bijkomende')
    nu = int(waarde(st, 'F8'))
    kol = lambda q: S.QCOLS[q - int(jaar) * 4 - 1]
    regels = [(S.DAEB_KOP + 1, 'AK fee na akkoord VO', S.COLS[0], 500000), (S.DAEB_KOP + 2, 'AK fee na akkoord DO', kol(nu + 2), 300000),
              (S.DAEB_KOP + 10, 'Bijkomende kosten TKO', kol(nu + 3), 800000), (S.DAEB_KOP + 11, '', kol(nu + 4), 100)]
    for r, lab, c, v in regels:
        o.getCellRangeByName('B%d' % r).setString(lab)
        o.getCellRangeByName('%s%d' % (c, r)).setValue(v)
    inv = doc.Sheets.getByName('Invoer')
    rij = {tekst(inv, 'C%d' % r): r for r in range(8, 90) if tekst(inv, 'C%d' % r)}
    rp = rij['PEW']
    pew_f = inv.getCellRangeByName('F%d' % rp).getFormula()
    inv.getCellRangeByName('F%d' % rp).setValue(-1617018)
    o.getCellRangeByName('D%d' % S.DAEB_AANTAL).setValue(78)
    doc.calculateAll()
    k_ = doc.Sheets.getByName('_koppeling')
    ok('100% DAEB handmatig: fee-componenten zonder totaal tellen (som van hun regels)',
       waarde(k_, 'C407') == 2 and abs(waarde(k_, 'D408') - 800000) < 1 and abs(waarde(k_, 'D409') - 800000) < 1,
       'componenten %s, AK %s, Bijkomende %s' % (waarde(k_, 'C407'), waarde(k_, 'D408'), waarde(k_, 'D409')))
    m_ = doc.Sheets.getByName('Model')
    ok('100% DAEB handmatig, met aantal DAEB-woningen: de fees staan in de termijnengrafiek (Dashboard / dia)',
       waarde(m_, 'BY96') > 0, 'rijen BT-blok %s' % waarde(m_, 'BY96'))
    # termijnengrafiek: ontvangen fee (actuals) donkergrijs over de gerealiseerde periode, bedragen in duizenden
    banen = [r for r in range(11, 141) if waarde(m_, 'GS%d' % r) in (3, 6)]
    ontv = [r for r in banen if waarde(m_, 'VQ%d' % r) == 1]
    toek = [r for r in banen if tekst(m_, 'LB%d' % r) not in ('', '#N/A')]
    b97, b98 = waarde(m_, 'BY97'), waarde(m_, 'BY98')
    labels = [tekst(m_, 'L%s7' % c) for c in 'DEFGHIJKLM']
    ok('termijnengrafiek: ontvangen fee als donkergrijze balk over de gerealiseerde periode (niet goud in het laatste kwartaal)',
       ontv and all(waarde(m_, 'ID%d' % r) == b97 and abs(waarde(m_, 'VS%d' % r) - (b98 - b97)) < 1e-9
                    and tekst(m_, 'LB%d' % r) == '#N/A' for r in ontv) and toek and not set(ontv) & set(toek),
       '%d banen ontvangen, %d nog te ontvangen' % (len(ontv), len(toek)))
    ok('termijnengrafiek: bedragen in duizenden met ✓ bij ontvangen (€500k), titel en legenda',
       '✓ €500k' in labels and '€300k' in labels and '€800k' in labels and not any('M' in x for x in labels if x != '(uit)')
       and '(€500k ontvangen)' in tekst(m_, 'BY319') and 'mln' not in tekst(m_, 'BY319')
       and 'donkergrijs = fee ontvangen' in tekst(m_, 'BY320'),
       '%s · %s' % ([x for x in labels if x != '(uit)'], tekst(m_, 'BY319')))
    q_om = [waarde(inv, 'F%d' % r) for r in range(8, rij['Totaal']) if tekst(inv, 'B%d' % r)]
    blok = waarde(o, '%s%d' % (S.CHK, S.DAEB_TOT))
    ok('100% DAEB handmatig: cashflow = DAEB-blok, niet negatief (ook bij een negatieve SAP-PEW)',
       min(q_om) > -1 and abs(sum(q_om) - blok) < 1, 'som %.0f, blok %.0f, laagste %.0f' % (sum(q_om), blok, min(q_om)))
    msg = tekst(o, '%s%d' % (S.STAT, S.DAEB_KOP + 11))
    ok('DAEB-regel zonder naam met een bedrag: rode melding', msg.startswith('FOUT'), msg)
    inv.getCellRangeByName('F%d' % rp).setFormula(pew_f)
    for r, lab, c, v in regels:
        o.getCellRangeByName('B%d' % r).setString('')
        o.getCellRangeByName('%s%d' % (c, r)).setString('')
    o.getCellRangeByName('C%d' % (r1 + 1)).setString('')
    o.getCellRangeByName('D%d' % S.DAEB_AANTAL).setString('')
    st.getCellRangeByName('D6').setString('standaard')
    o.getCellRangeByName('D%d' % r1).setString('handmatig')
    o.getCellRangeByName('C%d' % r1).setString('')
    o.getCellRangeByName('E%d' % r1).setString('')
    doc.calculateAll()
    if vba_doc is not None:
        vst = vba_doc.Sheets.getByName('Start')
        vst.getCellRangeByName('D6').setString('100% DAEB')
        sp = vba_doc.getScriptProvider()
        sp.getScript('vnd.sun.star.script:VBAProject.FOWerkbestand.WeergaveBijwerken?language=Basic&location=document').invoke((), (), ())
        weg = [n for n in ('Aansluiting opbrengsten', 'Prijslijst dump') if not vba_doc.Sheets.getByName(n).IsVisible]
        vst.getCellRangeByName('D6').setString('standaard')
        sp.getScript('vnd.sun.star.script:VBAProject.FOWerkbestand.WeergaveBijwerken?language=Basic&location=document').invoke((), (), ())
        terug = all(vba_doc.Sheets.getByName(n).IsVisible for n in ('Aansluiting opbrengsten', 'Prijslijst dump'))
        ok('100% DAEB (macro): Aansluiting en Prijslijst dump verborgen, bij standaard weer zichtbaar', len(weg) == 2 and terug, str(weg))


def daeb100_fo(pad):
    """test-FO 100% DAEB uit het demo-FO: aanneemsom in 2. Ontw PEW (huidig, G8) = 0 (geanonimiseerd, alleen tijdelijk)"""
    from xlsxpkg import Package, Sheet, SST
    shutil.copy(S.DEMO, pad)
    pkg = Package(pad)
    sst = SST(pkg.x('xl/sharedStrings.xml'))
    part = pkg.sheet_part('2. Ontw PEW')
    sh = Sheet(pkg.x(part), sst)
    sh.set_value('G8', 0)
    pkg.put(part, sh.t)
    pkg.save(pad)
    return pad


def t_daeb100_inlezen(lo):
    """Oud FO inlezen herkent 100% DAEB (aanneemsom 0 in het PEW): Start D6, opbrengsten als fee, cashflow gelijk"""
    import openpyxl
    tmp = tempfile.mkdtemp(prefix='daeb100_')
    fo = daeb100_fo(os.path.join(tmp, 'daeb100_fo.xlsx'))
    uit = os.path.join(tmp, 'daeb100.xlsm')
    code, log = run([sys.executable, 'tools/bouw.py', '--oud', fo, '--project', 'Test', '--out', uit])
    ok('100% DAEB inlezen (Python): omzetten', code == 0 and '100% DAEB herkend' in log, log[-300:])
    if code != 0:
        return
    wb = openpyxl.load_workbook(uit)
    o = wb['CF - opbrengsten']
    ok('100% DAEB inlezen (Python): Start D6 = 100% DAEB, fee = PEW-opbrengsten',
       wb['Start']['D6'].value == '100% DAEB' and abs((o['E%d' % (S.DAEB_KOP - 3)].value or 0) - 26939545.45) < 1,
       '%r, fee %r' % (wb['Start']['D6'].value, o['E%d' % (S.DAEB_KOP - 3)].value))
    t_controleer(uit, fo, '100% DAEB inlezen (Python)', 4)
    kopie = os.path.join(lo.tmp, 'daeb100_py.xlsm')
    controleer.testkopie(uit, kopie)
    py = lo.open(kopie)
    jaren_als_getal(py)
    py.calculateAll()
    vd = t_vba(lo, fo, '100% DAEB inlezen', python_doc=py)
    try:
        ok('100% DAEB inlezen (VBA): Start D6 = 100% DAEB', tekst(vd.Sheets.getByName('Start'), 'D6') == '100% DAEB',
           tekst(vd.Sheets.getByName('Start'), 'D6'))
    finally:
        vd.close(True)
        py.close(True)


def t_bt_raster():
    """bouwtermijnengrafiek (dia en Dashboard): kwartaallijnen duidelijker, grafiek doorzichtig (banden erachter)"""
    import zipfile
    uit = []
    for f, n in ((PPTX, 'ppt/charts/chart5.xml'), (SJABLOON, 'xl/charts/chart5.xml')):
        c = zipfile.ZipFile(f).read(n).decode()
        uit.append('CBD5E1' in c and '64748B' in c and 'EDEFF2' not in c and '</c:chart><c:spPr><a:noFill/>' in c.replace('\n', ''))
    ok('bouwtermijnengrafiek: kwartaallijnen en jaarlijnen duidelijker, achtergrond doorzichtig (dia en Dashboard)', all(uit), str(uit))
    from lxml import etree
    C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    uit = []
    for f, n in ((PPTX, 'ppt/charts/chart5.xml'), (SJABLOON, 'xl/charts/chart5.xml')):
        t = etree.fromstring(zipfile.ZipFile(f).read(n))
        sers = list(t.iter(C + 'ser'))
        nm = lambda x: ''.join(v.text or '' for v in x.find(C + 'tx').iter(C + 'v')) if x.find(C + 'tx') is not None else ''
        orde = {nm(x): int(x.find(C + 'order').get('val')) for x in sers}
        idx = [x.find(C + 'idx').get('val') for x in sers]
        ordes = [x.find(C + 'order').get('val') for x in sers]
        fg = next((x for x in sers if nm(x) == 'Fee gerealiseerd'), None)
        uit.append(fg is not None and orde.get('DAEB-fee') == orde['Fee gerealiseerd'] + 1 and len(set(idx)) == len(idx)
                   and len(set(ordes)) == len(ordes) and '6B7280' in etree.tostring(fg).decode())
    vba = open(os.path.join(ROOT, 'vba', 'CashflowNaarPowerPoint.bas'), 'rb').read().decode('cp1252')
    ok('bouwtermijnengrafiek: reeks \'Fee gerealiseerd\' (donkergrijs) direct vóór DAEB-fee (dia en Dashboard), blok 121 kolommen',
       all(uit) and 'Private Const KOL_BT As Long = 121' in vba, str(uit))


def t_termijnen_schema(lo):
    """bouwtermijnentabel: twee termijnschema's -> een blok per schema met een kopregel; 'Start bouw' per schema apart"""
    from xlsxpkg import col2num, num2col  # noqa: F401
    kopie = os.path.join(lo.tmp, 'schema.xlsm')
    controleer.testkopie(DEMO_WB, kopie)
    d = lo.open(kopie)
    try:
        jaren_als_getal(d)
        w = d.Sheets.getByName('Woningtypes')
        A = ['Start bouw', 'Na fundering', 'Prefab casco', 'Buitenmetselwerk', 'Oplevering woning']
        B = ['Start bouw', 'Ruwe begane grondvloer', 'Ruwe 1e verdiepingsvloer', 'Dak waterdicht', 'Oplevering woning']
        for k in range(1, 11):
            c = 2 + 3 * (k - 1)                        # 0-based kolom van type k
            w.getCellByPosition(c, 7).setValue(10 if k <= 4 else 0)
            if k > 4:
                continue
            w.getCellByPosition(c, 6).setString('Type %s%d' % ('H' if k <= 2 else 'G', k))
            w.getCellByPosition(c, 9).setValue(2027)        # start bouw Q2 2027 (rij 10/11)
            w.getCellByPosition(c, 10).setValue(2)
            for t in range(10):
                namen = A if k <= 2 else B
                for dc, v in ((0, namen[t] if t < 5 else None), (1, 0.2 if t < 5 else None), (2, t + 1 if t < 5 else None)):
                    cel = w.getCellByPosition(c + dc, 15 + t)
                    if v is None:
                        cel.setString('')
                    elif isinstance(v, str):
                        cel.setString(v)
                    else:
                        cel.setValue(v)
        d.calculateAll()
        m, h = d.Sheets.getByName('Model'), d.Sheets.getByName('_koppeling')
        rijen = [(int(waarde(m, 'GS%d' % r)), tekst(m, 'GT%d' % r)) for r in range(11, 141)]
        kop = [t for s_, t in rijen if s_ == 7]
        banen = [t for s_, t in rijen if s_ == 3 and t.strip()]
        ok('termijnen per schema: 2 schema\'s, een kopregel per schema met de types',
           waarde(h, 'C803') == 2 and len(kop) == 2 and 'TYPE H1' in kop[0] and 'TYPE G3' in kop[1], '%s · %s' % (waarde(h, 'C803'), kop))
        ok('termijnen per schema: eerst alle termijnen van schema 1, dan schema 2; Start bouw per schema apart',
           banen.count('Start bouw') == 2 and banen.index('Buitenmetselwerk') < banen.index('Ruwe begane grondvloer')
           and banen[:5] == A, str(banen)[:300])
        blok = [[h.getCellRangeByName('%s%d' % (c, r)).getString() for c in 'EFGHIJ'] for r in (806, 807)]
        ok('lijnen per schema: start bouw en oplevering per blok (Q2 ’27 → Q2 ’28), eerste/laatste rij',
           all(b[4] == 'start bouw Q2 ’27' and b[5] == 'oplevering Q2 ’28' for b in blok) and int(blok[0][1]) < int(blok[1][0]),
           str(blok))
        lab = [r for r in range(820, 950) if waarde(h, 'E%d' % r) == 1]
        eerste = [waarde(h, 'I%d' % r) for r in lab]
        zebra = sum(waarde(h, 'J%d' % r) for r in range(820, 950))
        ok('hulplijnen: per termijn het eerste kwartaal; om en om banden', len(lab) == 10 and min(eerste) == 8110
           and max(eerste) == 8114 and zebra > 0, '%d labels, kwartalen %s, %d bandrijen' % (len(lab), eerste, zebra))
    finally:
        d.close(True)


def t_daeb_pct(lo):
    """DAEB-blok: % en kwartaal per fee-regel optioneel; bedrag = % x totaal van de fee-component (op naam) in dat kwartaal;
    wat niet in een kwartaal staat gaat naar de restregel en wordt gelijk verdeeld van start bouw (of nu) t/m oplevering;
    korte meldingen (passen in kolom A)"""
    kopie = os.path.join(lo.tmp, 'daeb_pct.xlsm')
    controleer.testkopie(SJABLOON, kopie)
    d = lo.open(kopie)
    try:
        st, o = d.Sheets.getByName('Start'), d.Sheets.getByName('CF - opbrengsten')
        for ref, v in (('C7', 2027), ('D7', 1), ('C8', 2026), ('D8', 4), ('C9', 2028), ('D9', 4)):   # start bouw, nu, oplevering
            st.getCellRangeByName(ref).setValue(v)
        c1, c2 = S.DAEB_KOP - 3, S.DAEB_KOP - 2
        rest1, rest2 = S.DAEB_KOP + 9, S.DAEB_KOP + 18
        for r, naam, tot in ((c1, 'AK', 1000000), (c2, 'Bijkomende', 2000000)):
            o.getCellRangeByName('C%d' % r).setString(naam)
            o.getCellRangeByName('E%d' % r).setValue(tot)
        regels = [(1, 'AK fee na akkoord SO', 0.3, 'actuals'), (2, 'AK fee na akkoord DO', 0.7, '2027 Q3'),
                  (6, 'Bijkomende kosten TKO', 0.4, 'Q4 2027'), (10, 'Bijkomende kosten fout', 0.1, 'Q5 2027'),
                  (11, 'Bijkomende kosten start bouw', 0.2, ''), (12, 'Bijkomende kosten oplevering', 0.2, '2028-Q4')]
        for i, lab, pc, q in regels:
            r = S.DAEB_KOP + i
            o.getCellRangeByName('B%d' % r).setString(lab)
            o.getCellRangeByName('C%d' % r).setValue(pc)
            if q:
                o.getCellRangeByName('D%d' % r).setString(q)
        d.calculateAll()
        jaar = int(waarde(o, 'D3'))
        kol = lambda idx: S.COLS[idx - jaar * 4]
        cel = lambda c, i: '%s%d' % (c, S.DAEB_KOP + i)
        verwacht = [(1, 'G', 300000), (2, kol(2027 * 4 + 3), 700000), (6, kol(2027 * 4 + 4), 800000), (12, kol(2028 * 4 + 4), 400000)]
        goed = all(abs(waarde(o, cel(c, i)) - v) < 0.01 and abs(waarde(o, cel(S.CHK, i)) - v) < 0.01 for i, c, v in verwacht)
        tot = waarde(o, '%s%d' % (S.CHK, S.DAEB_TOT))
        ok('DAEB-blok: % en kwartaal per fee-regel -> % x totaal van de component (op naam) in dat kwartaal',
           goed and abs(tot - 3000000) < 0.01, 'totaal %.0f · %s' % (tot, [(i, waarde(o, cel(S.CHK, i))) for i, _, _ in verwacht]))
        # Bijkomende: geplaatst 800k + 400k -> rest 800k in 2027 Q1 t/m 2028 Q4 (8 x 100k); regel zonder kwartaal: geen melding
        venster = [kol(2027 * 4 + 1 + j) for j in range(8)]
        per = {c: waarde(o, '%s%d' % (c, rest2)) for c in S.COLS}
        lab2, lab1 = tekst(o, 'C%d' % rest2), tekst(o, 'C%d' % rest1)
        ok('DAEB-blok: zonder kwartaal geen melding; wat niet in een kwartaal staat (rest) gelijk verdeeld van start bouw t/m oplevering',
           all(abs(per[c] - 100000) < 0.01 for c in venster) and abs(sum(per.values()) - 800000) < 0.01
           and abs(waarde(o, '%s%d' % (S.CHK, rest2)) - 800000) < 0.01 and 'rest Bijkomende' in lab2 and '2027 Q1' in lab2
           and '2028 Q4' in lab2 and not lab1 and waarde(o, '%s%d' % (S.CHK, rest1)) == 0
           and tekst(o, cel(S.STAT, 11)) == '' and abs(waarde(o, cel('E', 11)) - 400000) < 0.01,
           '%r · %s · regel zonder kwartaal: E %.0f, melding %r' % (lab2, [round(per[c]) for c in venster], waarde(o, cel('E', 11)),
                                                                  tekst(o, cel(S.STAT, 11))))
        m10 = tekst(o, cel(S.STAT, 10))
        lang = [m for m in (tekst(o, '%s%d' % (S.STAT, r)) for r in range(c1, S.DAEB_TOT)) if len(m) > 36]
        ok('DAEB-blok: korte meldingen (passen in kolom A); kwartaal onbekend = FOUT', m10 == 'FOUT: kwartaal onbekend (2027 Q3)'
           and tekst(o, cel('A', 10)) == m10 and not lang, '%r · te lang: %s' % (m10, lang))
        ok('CF-overzicht: zonder PEW wordt de planning niet geschaald -> LET OP "niet geschaald"',
           'niet geschaald' in tekst(o, 'D%d' % (S.DAEB_VERKOOP + 15)), tekst(o, 'D%d' % (S.DAEB_VERKOOP + 15)))
        # huidig kwartaal later dan start bouw: de rest begint nu (2027 Q3 t/m 2028 Q4 = 6 kwartalen)
        st.getCellRangeByName('C8').setValue(2027)
        st.getCellRangeByName('D8').setValue(3)
        d.calculateAll()
        per = [waarde(o, '%s%d' % (kol(2027 * 4 + 1 + j), rest2)) for j in range(8)]
        ok('DAEB-blok: rest vanaf het huidige kwartaal als dat later is dan start bouw',
           per[:2] == [0, 0] and all(abs(v - 800000 / 6) < 0.01 for v in per[2:]) and '2027 Q3' in tekst(o, 'C%d' % rest2),
           '%s · %r' % ([round(v) for v in per], tekst(o, 'C%d' % rest2)))
        # afwijkend bedrag: binnen 0,5% of in de actuals geen melding (het verschil gaat naar de rest); daarboven LET OP;
        # regels samen hoger dan het totaal: LET OP op de component en geen rest
        o.getCellRangeByName(cel(kol(2028 * 4 + 4), 12)).setValue(401000)
        o.getCellRangeByName(cel('G', 1)).setValue(250000)
        d.calculateAll()
        klein = (tekst(o, cel(S.STAT, 12)), tekst(o, cel(S.STAT, 1)), waarde(o, '%s%d' % (S.CHK, rest1)))
        o.getCellRangeByName(cel(kol(2028 * 4 + 4), 12)).setValue(2500000)
        d.calculateAll()
        groot = (tekst(o, cel(S.STAT, 12)), tekst(o, '%s%d' % (S.STAT, c2)), tekst(o, 'A%d' % c2), waarde(o, '%s%d' % (S.CHK, rest2)))
        ok('DAEB-blok: afwijking ≤ 0,5% of in de actuals zonder melding (verschil naar de rest); groter -> LET OP; regels > totaal '
           '-> LET OP op de component, geen rest',
           klein[:2] == ('', '') and abs(klein[2] - 50000) < 0.01 and groot[0] == 'LET OP: bedrag ≠ % × totaal'
           and groot[1] == 'LET OP: regels hoger dan het totaal' and groot[2] == groot[1] and groot[3] == 0, '%s · %s' % (klein, groot))
    finally:
        d.close(True)


def t_pew_leidend(doc):
    """de PEW (FO - huidig, 2. Ontw PEW) is leidend: past de planning vanaf nu niet in PEW − actuals, dan een LET OP onder de
    cashflow en op Start (blok 3 kolom G, blok 4); het totaal blijft de PEW"""
    st, o, inv = (doc.Sheets.getByName(n) for n in ('Start', 'CF - opbrengsten', 'Invoer'))
    rpl = S.DAEB_VERKOOP + 4 + 11
    rij = {tekst(inv, 'C%d' % r): r for r in range(8, 90) if tekst(inv, 'C%d' % r)}
    rt, rp = rij['Totaal'], rij['PEW']
    rs = next(r for r in range(31, 50) if tekst(st, 'B%d' % r).startswith('Cashflow sluit aan'))

    def stand():
        doc.calculateAll()
        return (tekst(o, 'D%d' % rpl), tekst(st, 'G24'), tekst(st, 'D%d' % rs), waarde(inv, 'F%d' % rt), waarde(inv, 'F%d' % rp))
    voor = stand()
    c1 = S.DAEB_KOP - 3
    o.getCellRangeByName('C%d' % c1).setString('AK')
    o.getCellRangeByName('E%d' % c1).setValue(round(voor[4] * 0.5))      # fees die niet in de PEW staan, zonder regels
    na = stand()
    o.getCellRangeByName('C%d' % c1).setString('')
    o.getCellRangeByName('E%d' % c1).setString('')
    terug = stand()
    ok('PEW leidend: planning past in PEW − actuals -> OK onder de cashflow en op Start', voor[:3] == ('OK', '', 'OK'), str(voor[:3]))
    ok('PEW leidend: fees die niet in de PEW staan -> LET OP "teruggeschaald" onder de cashflow en op Start (G24, blok 4); '
       'totaal blijft de PEW',
       na[0].startswith('LET OP: planning opbrengsten vanaf nu') and 'teruggeschaald' in na[0] and na[1].startswith('LET OP')
       and na[2] == 'LET OP' and abs(na[3] - na[4]) < 1, '%s · %s · totaal %.0f, PEW %.0f' % (na[0][:130], na[2], na[3], na[4]))
    ok('PEW leidend: fees weer weg -> weer OK', terug[:3] == voor[:3], str(terug[:3]))


def t_sko_aantal_leeg(lo):
    """leeg sjabloon: SKO-regel zonder aantal (zoals Y: VON 1.000, grond 526, termijnen 300) telt als 1 woning in de
    aansluiting per woningtype; met aantal 2 het dubbele"""
    kopie = os.path.join(lo.tmp, 'sko_leeg.xlsm')
    controleer.testkopie(SJABLOON, kopie)
    d = lo.open(kopie)
    try:
        p = d.Sheets.getByName('Aansluiting opbrengsten')
        a = S.p_aans(1)
        r = S.SKO1
        for c_, v in (('naam', 'Y'), ('cat', 1), ('von', 1000), ('grond', 526), ('termijnen', 300)):
            cel = p.getCellRangeByName('%s%d' % (S.SKO[c_], r))
            cel.setString(v) if isinstance(v, str) else cel.setValue(v)
        d.calculateAll()
        een = (waarde(p, 'B%d' % (a + 2)), waarde(p, 'B%d' % (a + 3)), tekst(p, '%s%d' % (S.SKO['status'], r)))
        p.getCellRangeByName('%s%d' % (S.SKO['aantal'], r)).setValue(2)
        d.calculateAll()
        twee = (waarde(p, 'B%d' % (a + 2)), waarde(p, 'B%d' % (a + 3)))
        ok('SKO per woningtype: regel zonder aantal telt als 1 woning in de aansluiting (aantal 2 = dubbel)',
           een[:2] == (526, 300) and een[2].startswith('OK') and twee == (1052, 600), 'leeg %s · aantal 2 %s' % (een, twee))
    finally:
        d.close(True)


def t_sko_prijslijst(doc):
    """Aansluiting opbrengsten: SKO ≠ prijslijst -> rode FOUT (totaalrij per type, blok, Start); totaal over alle types in het
    overzicht"""
    p, st = doc.Sheets.getByName('Aansluiting opbrengsten'), doc.Sheets.getByName('Start')
    a = S.p_aans(1)
    tz, rb = a + 2 + len(S.P_REGELS), a + 2
    rt = S.P_OVZ1 - 1 + S.NT + 1
    rs = next((r for r in range(31, 50) if tekst(st, 'B%d' % r).startswith('Aansluiting prijslijst')), None)
    doc.calculateAll()
    # SKO gelijk aan de prijslijst -> geen fout; +10.000 -> rode FOUT met het verschil
    f = p.getCellRangeByName('B%d' % rb).getFormula()
    doc.calculateAll()
    p.getCellRangeByName('B%d' % rb).setValue(waarde(p, 'B%d' % rb) + waarde(p, 'D%d' % tz) - waarde(p, 'B%d' % tz))
    doc.calculateAll()
    gelijk = (tekst(p, 'J%d' % tz), tekst(p, 'E%d' % tz))
    p.getCellRangeByName('B%d' % rb).setValue(waarde(p, 'B%d' % rb) + 10000)
    doc.calculateAll()
    na = (tekst(p, 'J%d' % tz), tekst(p, 'E%d' % tz), tekst(p, 'J%d' % a), tekst(st, 'D%d' % rs) if rs else '?')
    tot = (tekst(p, 'I%d' % rt), waarde(p, 'G%d' % rt) - waarde(p, 'F%d' % rt), tekst(p, 'L%d' % rt))
    p.getCellRangeByName('B%d' % rb).setFormula(f)
    doc.calculateAll()
    ok('Aansluiting: SKO ≠ prijslijst -> rode FOUT met het verschil (totaalrij), blok en Start FOUT; gelijk -> geen fout',
       gelijk == ('', '') and na[0] == 'FOUT' and 'verschil 10' in na[1] and na[2] == 'FOUT' and na[3] == 'FOUT',
       'gelijk %s · na %s' % (gelijk, na))
    ok('Aansluiting: SKO ↔ prijslijst op totaalniveau (alle woningtypes) in het overzicht, met het verschil',
       tot[0].startswith('SKO ≠ prijslijst') and abs(tot[1]) >= 1 and tot[2].startswith('FOUT: SKO ≠ prijslijst (totaal)'),
       '%s · %.0f · %s' % tot)


def t_vba_namen():
    """VBA: geen procedure met dezelfde naam als een module (Excel vindt dan de macro niet: 'kan niet worden uitgevoerd')"""
    import glob
    mods, procs = {}, {}
    for f in glob.glob(os.path.join(ROOT, 'vba', '*.bas')) + glob.glob(os.path.join(ROOT, 'vba', '*.cls')):
        t = open(f, 'rb').read().decode('cp1252')
        m = re.search(r'Attribute VB_Name = "([^"]+)"', t)
        naam = m.group(1) if m else os.path.splitext(os.path.basename(f))[0]
        mods[naam.lower()] = naam
        for p in re.findall(r'^(?:Public |Private )?(?:Sub|Function) (\w+)', t, re.M):
            procs.setdefault(p.lower(), []).append(naam)
    dubbel = ['%s (module %s)' % (mods[p], ', '.join(v)) for p, v in procs.items() if p in mods]
    ok('VBA: geen macro met dezelfde naam als een module', not dubbel, ', '.join(dubbel))


def t_overzetten(lo, demo):
    """FO overzetten (los bestand): het demo-werkbestand in een kopie van het sjabloon -> zelfde cashflow"""
    sj, oud = os.path.join(lo.tmp, 'oz_sjabloon.xlsm'), os.path.join(lo.tmp, 'oz_werk.xlsm')
    shutil.copy(SJABLOON, sj)
    shutil.copy(DEMO_WB, oud)
    oz = os.path.join(lo.tmp, 'FO_overzetten.xlsm')
    if not os.path.exists(os.path.join(OUT, 'FO_overzetten.xlsm')):
        import overzetten
        overzetten.maak()
    shutil.copy(os.path.join(OUT, 'FO_overzetten.xlsm'), oz)
    d = lo.open(oz, macros=True)
    if d is None:
        ok('FO overzetten (los bestand): opent in LibreOffice', False, oz)
        return
    try:
        d.getScriptProvider().getScript('vnd.sun.star.script:VBAProject.modOverzetten.OverzettenTest?language=Basic&location=document'
                                         ).invoke((sj, oud), (), ())
        ws = d.Sheets.getByName('Overzetten')
        status, nieuw, uitleg = tekst(ws, 'D12'), tekst(ws, 'C12'), tekst(ws, 'E12')
    except Exception as e:
        ok('FO overzetten (los bestand): macro draait', False, str(e)[:200])
        return
    finally:
        d.close(True)
    # opslaan en de inhoud van het nieuwe bestand controleert LibreOffice niet betrouwbaar (Workbook.Save); de overname
    # zelf is getest in t_fo_overnemen. Hier: kopie gemaakt naast het oude bestand, overname gedraaid en OK gemeld
    ok('FO overzetten (los bestand): kopie <naam>_nieuw.xlsm naast het oude bestand, overname gedraaid en OK',
       status == 'OK' and os.path.exists(nieuw) and nieuw.endswith('oz_werk_nieuw.xlsm') and 'FO - actuals' in uitleg,
       '%s · %s · %s' % (status, os.path.basename(nieuw), uitleg[:100]))


def t_fo_overnemen(lo, demo):
    """FO overnemen: het gevulde demo-werkbestand in een leeg sjabloon -> zelfde cashflow, Start en PEW"""
    kopie = os.path.join(lo.tmp, 'overnemen.xlsm')
    controleer.testkopie(SJABLOON, kopie)
    d = lo.open(kopie, macros=True)
    try:
        try:
            lo.macro(d, 'FOOvernemenTest', (DEMO_WB,))
        except Exception as e:
            ok('FO overnemen (macro) draait', False, str(e)[:200])
            return
        jaren_als_getal(d)
        d.calculateAll()
        a, b = invoer_rijen(d), invoer_rijen(demo)
        verschil = [k for k in set(a) | set(b) if k not in a or k not in b or any(abs(x - y) > 1 for x, y in zip(a[k], b[k]))]
        ok('FO overnemen: cashflow (kosten, omzet, saldo per periode) gelijk aan het overgenomen werkbestand',
           a and not verschil, '%d periodes, verschil in %s' % (len(a), sorted(verschil)[:4]))
        s1, s2 = d.Sheets.getByName('Start'), demo.Sheets.getByName('Start')
        p1, p2 = d.Sheets.getByName('2. Ontw PEW'), demo.Sheets.getByName('2. Ontw PEW')
        ok('FO overnemen: Start (project, kwartalen) en 2. Ontw PEW gelijk',
           tekst(s1, 'C6') == tekst(s2, 'C6') and waarde(s1, 'F8') == waarde(s2, 'F8') and waarde(s1, 'F9') == waarde(s2, 'F9')
           and all(abs(waarde(p1, 'E%d' % r) - waarde(p2, 'E%d' % r)) < 0.01 for r in range(7, 28)),
           '%s / %s · %s' % (tekst(s1, 'C6'), tekst(s2, 'C6'), tekst(s1, 'B4')[:120]))
    finally:
        d.close(True)


def t_zonnepanelen(doc):
    """zonnepanelen (btw-vrij): per bouwnummer in Bouwnummers T, per type in Aansluiting AA, eigen regel in de aansluiting,
    lopen mee met de bouwtermijnen (gebruikt U), grond % zonder zonnepanelen, Corr naar SAP met een eigen SAP-nummer"""
    p, b, o = (doc.Sheets.getByName(n) for n in ('Aansluiting opbrengsten', 'Bouwnummers', 'CF - opbrengsten'))
    t, a = S.P_TYPE1, S.p_aans(1)
    rz = a + 2 + S.P_REGELS.index('Zonnepanelen')
    tz = a + 2 + len(S.P_REGELS)
    rijen = [r for r in range(S.P_BN1, S.P_BNN + 1) if waarde(b, '%s%d' % (S.P_BN['wt'], r)) == 1]
    so = __import__('fo_aanpassingen').sap_opzet(json.load(open(DEMO_WB.replace('.xlsm', '.opzet.json')))['opzet'])
    rb = so['b1'] + [x[0] for x in __import__('fo_aanpassingen').SAP_BOEKING].index('Zonnepanelen')
    rk = so['m1'] + so['regels'].index('Zonnepanelen')
    termijnen = lambda: sum(waarde(o, '%s%d' % (c, S.eu_rij(1, j))) for j in range(1, S.NTERM + 1) for c in S.COLS)

    def stand():
        doc.calculateAll()
        return {'aa': waarde(p, 'AA%d' % t), 'u': waarde(p, 'U%d' % t), 'x': waarde(p, 'X%d' % t), 'term': termijnen(),
                'd': waarde(p, 'D%d' % rz), 'g': waarde(p, 'G%d' % rz), 'j': tekst(p, 'J%d' % tz), 'boek': waarde(p, 'D%d' % rb),
                'dv': waarde(p, 'B%d' % tz) - waarde(p, 'D%d' % tz),
                'nr': tekst(p, 'B%d' % rb), 'open': waarde(p, 'D%d' % so['open']),
                'tot1': waarde(b, '%s%d' % ('U', rijen[0])) if rijen else 0}
    voor = stand()
    for r in rijen:
        b.getCellRangeByName('T%d' % r).setValue(1240)
    na = stand()
    n = len(rijen)
    p.getCellRangeByName('B%d' % rk).setValue(9500)
    met_nr = stand()
    p.getCellRangeByName('B%d' % rz).setValue(n * 1240)
    sko = stand()
    for r in rijen:
        b.getCellRangeByName('T%d' % r).setString('')
    for ref in ('B%d' % rk, 'B%d' % rz):
        p.getCellRangeByName(ref).setString('')
    terug = stand()
    pct = voor['term'] / voor['u'] if voor['u'] else 0
    ok('zonnepanelen: per type de som van de bouwnummers (btw-vrij, niet /1,21); regel Zonnepanelen = prijslijst; '
       'lopen mee met de bouwtermijnen; grond % zonder zonnepanelen',
       n > 0 and abs(na['aa'] - n * 1240) < 0.01 and abs(na['tot1'] - voor['tot1'] - 1240) < 0.01 and abs(na['d'] - n * 1240) < 0.01
       and abs(na['u'] - voor['u'] - n * 1240) < 0.01 and abs(na['x'] - voor['x']) < 1e-9
       and voor['term'] > 0 and abs(na['term'] - voor['term'] - n * 1240 * pct) < 1,
       '%d bouwnummers · AA %.0f · U %.0f -> %.0f · termijnen %.0f -> %.0f · grond %% %.4f -> %.4f'
       % (n, na['aa'], voor['u'], na['u'], voor['term'], na['term'], voor['x'], na['x']))
    ok('zonnepanelen: zonder SKO rode FOUT (SKO ≠ prijslijst), Corr naar SAP; zonder SAP-nummer bij Niet toegewezen, '
       'met nummer 9500 een eigen boeking; SKO ingevuld -> verschil SKO/prijslijst weer als voor',
       na['j'] == 'FOUT' and abs(na['dv'] - voor['dv'] + n * 1240) < 0.01 and abs(na['g'] - n * 1240) < 0.01 and na['boek'] == 0
       and abs(na['open'] - voor['open'] - n * 1240) < 0.01 and met_nr['nr'] == '9500' and abs(met_nr['boek'] - n * 1240) < 0.01
       and abs(met_nr['open'] - voor['open']) < 0.01 and abs(sko['dv'] - voor['dv']) < 0.01 and sko['j'] == voor['j']
       and abs(sko['g']) < 0.01,
       'zonder SKO %s, verschil %.0f -> %.0f / Corr %.0f / boeking %.0f / open %.0f · nummer %s boeking %.0f · met SKO %r Corr %.0f'
       % (na['j'], voor['dv'], na['dv'], na['g'], na['boek'], na['open'], met_nr['nr'], met_nr['boek'], sko['j'], sko['g']))
    ok('zonnepanelen: terugzetten -> zoals voor', all(abs(terug[k] - voor[k]) < 0.01 for k in ('aa', 'u', 'term', 'boek', 'open')),
       str({k: (voor[k], terug[k]) for k in ('aa', 'u', 'boek')}))


def t_overnemen_zonnepanelen(lo):
    """FO overnemen uit de vorige versie (commit 4d1435e, zonder kolom Zonnepanelen): Bouwnummers op kolomkop (een kolom die
    de gebruiker Zonnepanelen noemde -> nieuwe kolom T), de koppeling en de blokken op dezelfde rijen, geen oude
    totaalformule in de nieuwe invoercel van Zonnepanelen"""
    from xlsxpkg import Package, Sheet, SST
    oud = os.path.join(lo.tmp, 'vorige_versie.xlsm')
    try:
        with open(oud, 'wb') as f:
            f.write(subprocess.run(['git', 'show', '4d1435e:output/FO_werkbestand_sjabloon.xlsm'], cwd=ROOT,
                                   capture_output=True, check=True).stdout)
    except Exception as e:
        ok('FO overnemen uit de vorige versie: sjabloon van commit 4d1435e', False, str(e)[:200])
        return
    pkg = Package(oud)
    sst = SST(pkg.x('xl/sharedStrings.xml'))
    bn = Sheet(pkg.x(pkg.sheet_part('Bouwnummers')), sst)
    for ref, v in (('Q3', 'Zonnepanelen'), ('A4', 'B1'), ('Q4', 1240), ('R4', 50), ('A5', 'B2'), ('Q5', 1240)):
        bn.set_value(ref, v)
    pkg.put(pkg.sheet_part('Bouwnummers'), bn.t)
    a2 = S.p_aans(2)
    ao = Sheet(pkg.x(pkg.sheet_part('Aansluiting opbrengsten')), sst)
    for ref, v in (('B186', 9300), ('%s%d' % (S.P_TERM_NAAM, a2 + 2), 'Start bouw'), ('%s%d' % (S.P_TERM_PCT, a2 + 2), 0.1)):
        ao.set_value(ref, v)
    pkg.put(pkg.sheet_part('Aansluiting opbrengsten'), ao.t)
    sst.finish()
    pkg.put('xl/sharedStrings.xml', sst.t)
    pkg.save(oud)
    kopie = os.path.join(lo.tmp, 'overnemen_zp.xlsm')
    controleer.testkopie(SJABLOON, kopie)
    d = lo.open(kopie, macros=True)
    try:
        try:
            lo.macro(d, 'FOOvernemenTest', (oud,))
        except Exception as e:
            ok('FO overnemen uit de vorige versie (macro) draait', False, str(e)[:200])
            return
        d.calculateAll()
        b, p = d.Sheets.getByName('Bouwnummers'), d.Sheets.getByName('Aansluiting opbrengsten')
        rz = S.p_aans(1) + 2 + S.P_REGELS.index('Zonnepanelen')
        bnr = (tekst(b, 'A4'), waarde(b, 'T4'), waarde(b, 'T5'), tekst(b, 'Q4'), waarde(b, 'R4'), b.getCellRangeByName('U4').getFormula()[:12])
        aan = (waarde(p, 'B186'), tekst(p, 'B188'), p.getCellRangeByName('B%d' % rz).getFormula(),
               tekst(p, '%s%d' % (S.P_TERM_NAAM, a2 + 2)), waarde(p, '%s%d' % (S.P_TERM_PCT, a2 + 2)))
        ok('FO overnemen uit de vorige versie: Bouwnummers op kolomkop (Zonnepanelen -> kolom T, Bouwrente leeg), '
           'koppeling en blokken op dezelfde rijen, geen oude formule in de invoercel van Zonnepanelen',
           bnr[:5] == ('B1', 1240, 1240, '', 50) and bnr[5].startswith('=IF(') and aan[0] == 9300 and aan[1] == ''
           and aan[2] == '' and aan[3] == 'Start bouw' and abs(aan[4] - 0.1) < 1e-9, '%s · %s' % (bnr, aan))
    finally:
        d.close(True)


def t_prognose(doc):
    """prognose = PEW − actuals: totaal Invoer = PEW, kwartalen vóór het huidige = actuals; huidig kwartaal zelf kiezen
    (Start C8/D8, leeg = automatisch); CODA-posten in Behind the scens als getal"""
    inv, st = doc.Sheets.getByName('Invoer'), doc.Sheets.getByName('Start')
    rij = {tekst(inv, 'C%d' % r): r for r in range(8, 90) if tekst(inv, 'C%d' % r)}
    rt, rp, ra = rij.get('Totaal'), rij.get('PEW'), rij.get('actuals (dump, alles)')
    if not (rt and rp and ra):
        ok('prognose = PEW − actuals: hulpregels op Invoer', False, str(sorted(rij))[:200])
        return

    def stand():
        doc.calculateAll()
        nu = waarde(st, 'F8')
        voor = {c: sum(waarde(inv, '%s%d' % (c, r)) for r in range(8, rt - 1)
                       if tekst(inv, 'B%d' % r) and (waarde(inv, 'A%d' % r) < nu)) for c in 'DF'}
        return nu, {c: (waarde(inv, '%s%d' % (c, rt)), waarde(inv, '%s%d' % (c, rp)), waarde(inv, '%s%d' % (c, ra)), voor[c])
                    for c in 'DF'}
    nu0, a = stand()
    ok('prognose = PEW − actuals: totaal Invoer = PEW (kosten en omzet), kwartalen vóór nu = actuals',
       nu0 > 0 and all(abs(t - p_) < 1 and abs(v - x) < 1 for t, p_, x, v in a.values()),
       'huidig %s · %s' % (nu0, {c: [round(x) for x in v] for c, v in a.items()}))
    pew_f = inv.getCellRangeByName('D%d' % rp).getFormula()
    inv.getCellRangeByName('D%d' % rp).setValue(a['D'][1] + 1000000)
    _, b = stand()
    ok('prognose = PEW − actuals: PEW kosten +€1 mln → totaal kosten +€1 mln, actuals gelijk',
       abs(b['D'][0] - a['D'][0] - 1000000) < 1 and abs(b['D'][3] - a['D'][3]) < 1, '%.0f → %.0f' % (a['D'][0], b['D'][0]))
    inv.getCellRangeByName('D%d' % rp).setFormula(pew_f)
    j = int(nu0) // 4                     # één kwartaal later: index nu0 + 1 = j*4 + q
    q = int(nu0) + 1 - 4 * j
    st.getCellRangeByName('C8').setValue(j)
    st.getCellRangeByName('D8').setValue(q)
    nu1, c_ = stand()
    ok('huidig kwartaal zelf gekozen (Start C8/D8, één later): prognose schuift mee, totaal blijft PEW',
       nu1 == nu0 + 1 and all(abs(t - p_) < 1 and abs(v - x) < 1 for t, p_, x, v in c_.values()),
       '%s → %s, E8 %s' % (nu0, nu1, tekst(st, 'E8')))
    st.getCellRangeByName('C8').setString('')
    st.getCellRangeByName('D8').setString('')
    nu2, _ = stand()
    ok('huidig kwartaal leeg = automatisch uit de dump (AA8)', nu2 == nu0 == waarde(st, 'AA8'), '%s' % nu2)
    bs = doc.Sheets.getByName('Behind the scens')
    codes = [bs.getCellByPosition(0, r) for r in range(0, 120)]
    tekst_cijfers = [c.getString() for c in codes if c.getType().value == 'TEXT' and c.getString().strip().isdigit()]
    getallen = [c for c in codes if c.getType().value == 'VALUE']
    ok('Behind the scens: CODA-posten als getal (geen tekst-getallen in kolom A)', getallen and not tekst_cijfers,
       '%d getallen, tekst: %s' % (len(getallen), tekst_cijfers[:5]))


def t_scenarios(doc):
    p, o, k = (doc.Sheets.getByName(n) for n in ('Aansluiting opbrengsten', 'CF - opbrengsten', 'CF - kosten'))

    def bereken():
        doc.calculateAll()

    # kans grondtermijn
    m_, d_ = doc.Sheets.getByName('Model'), doc.Sheets.getByName('Dashboard')

    def scenariolijn():                 # cumulatieve opbrengsten van de scenariolijn (Model AL) per periode
        import itertools
        return list(itertools.accumulate(waarde(m_, 'AL%d' % r) for r in range(8, 68)))
    bereken()
    zonder = scenariolijn()
    p.getCellRangeByName('Y%d' % S.P_TYPE1).setValue(0.5)
    bereken()
    extra, netto = waarde(o, 'D%d' % (S.KT + 2)), waarde(o, 'D%d' % (S.KT + 4))
    ok('kans grondtermijn 50%: extra grondtermijn eerder, netto 0 over de looptijd', extra > 0 and abs(netto) < 1,
       'extra %.0f, netto %.0f' % (extra, netto))
    pp_ = doc.Sheets.getByName('PowerPoint')
    kans_rijen = [r for r in range(7, 200) if tekst(pp_, 'F%d' % r) in ('CF_KANS_LABEL', 'CF_KANS_WAARDE')]
    met_kans = [tekst(pp_, 'D%d' % r) for r in kans_rijen]
    met = scenariolijn()
    hoogste = max(b - a for a, b in zip(zonder, met))
    ok('kans grondtermijn in de scenariolijn (Dashboard Y27 = ja): eerder ontvangen, aan het eind gelijk, naam + kans grond',
       hoogste > 1 and abs(met[-1] - zonder[-1]) < 1 and tekst(m_, 'BY71').endswith('+ kans grond'),
       'hoogste stand extra %.0f, eind verschil %.0f, naam %r' % (hoogste, met[-1] - zonder[-1], tekst(m_, 'BY71')))
    d_.getCellRangeByName('Y27').setString('nee')
    bereken()
    uit = scenariolijn()
    ok('kans grondtermijn uit de scenariolijn (Dashboard Y27 = nee): scenariolijn als zonder kans',
       max(abs(a - b) for a, b in zip(zonder, uit)) < 1 and not tekst(m_, 'BY71').endswith('kans grond'))
    d_.getCellRangeByName('Y27').setString('ja')
    p.getCellRangeByName('Y%d' % S.P_TYPE1).setString('')
    bereken()
    zonder_kans = [tekst(pp_, 'D%d' % r) for r in kans_rijen]
    ok('dia 3: blok kans grondtermijn alleen als er een kans is ingesteld', len(kans_rijen) == 2 and all(met_kans)
       and not any(zonder_kans), 'met kans %s · zonder %s' % (met_kans, zonder_kans))
    m2 = doc.Sheets.getByName('Model')
    ok('eindsaldo: kwartaal = laatste kwartaal met opbrengsten of kosten (niet het einde van de horizon)',
       tekst(m2, 'BY33') != tekst(m2, 'E%d' % (7 + int(waarde(m2, 'BY8')))) or waarde(m2, 'BY341') >= waarde(m2, 'BY8'),
       'BY33 %s, einde horizon %s' % (tekst(m2, 'BY33'), tekst(m2, 'E%d' % (7 + int(waarde(m2, 'BY8'))))))
    # eindsaldo vorige prognose als die minder ver doorloopt dan het model (Invoer J leeg aan het eind): niet 'was €0,0M'
    inv = doc.Sheets.getByName('Invoer')
    if waarde(m2, 'BY14') == 1 and waarde(m2, 'BY8') > 4:
        jr = 6 + int(waarde(m2, 'B%d' % (7 + int(waarde(m2, 'BY8')))))      # rij in Invoer J van de laatste periode
        bewaar = {r: inv.getCellRangeByName('J%d' % r).getFormula() for r in range(jr - 3, jr + 1)}
        for r in bewaar:
            inv.getCellRangeByName('J%d' % r).setString('')
        bereken()
        laatst = next(r for r in range(jr - 4, 6, -1) if inv.getCellRangeByName('J%d' % r).getString() != '')
        verwacht = waarde(inv, 'J%d' % laatst) * 1000
        pp_tekst = next((tekst(pp_, 'D%d' % r) for r in range(7, 200) if tekst(pp_, 'F%d' % r) == 'KPI3_WAS'), '')
        ok('eindsaldo vorige prognose: laatste gevulde kwartaal als de vorige prognose korter is (niet "was €0,0M")',
           abs(waarde(m2, 'BY35') - verwacht) < 1 and verwacht != 0 and '0,0M' not in pp_tekst,
           'BY35 %.0f, verwacht %.0f, %s' % (waarde(m2, 'BY35'), verwacht, pp_tekst))
        for r, f in bewaar.items():
            inv.getCellRangeByName('J%d' % r).setFormula(f)
        bereken()
    else:
        ok('eindsaldo vorige prognose: demo heeft een vorige prognose', False, 'BY14 %s' % waarde(m2, 'BY14'))
    # parkeren naar rato van de bouwtermijnen
    cel = 'D%d' % (S.p_aans(1) + 2 + S.P_REGELS.index('Opbrengsten parkeren'))
    p.getCellRangeByName(cel).setValue(1000000)
    bereken()
    som = waarde(o, '%s%d' % (S.CHK, S.OVR2))
    ok('parkeren €1 mln naar rato van de bouwtermijnen: volledig verdeeld', abs(som - 1000000) < 1, 'verdeeld %.0f' % som)
    bt = [waarde(o, '%s%d' % (c, S.OVR2)) for c in S.COLS]
    o.getCellRangeByName('C%d' % S.OVR2).setString('grond + bouwtermijnen')
    bereken()
    gb = [waarde(o, '%s%d' % (c, S.OVR2)) for c in S.COLS]
    basis = [sum(waarde(o, '%s%d' % (c, S.tr(k) + r_)) for k in range(1, S.NT + 1) for r_ in (4, 5)) for c in S.COLS]
    ok('parkeren €1 mln naar rato van grond + bouwtermijnen: volledig verdeeld, volgt grond en bouw, anders dan alleen bouwtermijnen',
       abs(sum(gb) - 1000000) < 1 and sum(basis) > 0 and all(abs(g - 1000000 * b / sum(basis)) < 1 for g, b in zip(gb, basis))
       and any(abs(g - b) > 1 for g, b in zip(gb, bt)), 'verdeeld %.0f' % sum(gb))
    o.getCellRangeByName('C%d' % S.OVR2).setString('bouwtermijnen')
    p.getCellRangeByName(cel).setString('')
    # Voorstel met een zelf ingevuld kwartaal
    r = S.K_POST1
    oud = {c: k.getCellByPosition(c, r - 1).getFormula() for c in range(S.C_ACT - 1, S.C_QN)}
    methode = tekst(k, 'C%d' % r)
    k.getCellRangeByName('C%d' % r).setString('Voorstel')
    for c in range(S.C_Q1 - 1, S.C_QN):
        k.getCellByPosition(c, r - 1).setValue(0)
    k.getCellByPosition(S.C_Q1 - 1 + 3, r - 1).setValue(1500000)           # Q4 van het eerste jaar
    bereken()
    pew, verdeeld = waarde(k, 'D%d' % r), waarde(k, 'E%d' % r)
    ok('Voorstel (nullen + één zelf ingevuld kwartaal): verdeeld = PEW', abs(pew - verdeeld) < 10 and not tekst(k, 'A%d' % r),
       'PEW %.0f, verdeeld %.0f' % (pew, verdeeld))
    k.getCellRangeByName('C%d' % r).setString(methode)
    for c, f in oud.items():
        k.getCellByPosition(c, r - 1).setFormula(f)
    # ABK als % van de andere kosten (demo-FO: =SUM(L59:L69)*$E$70): loopt mee als een andere post schuift
    pn = S.K_POSTN
    vr = next(r for r in range(S.K_POSTN + 1, S.K_POSTN + 120)
              if k.getCellRangeByName('B%d' % r).getFormula().replace(';', ',') == '=IF(B%d="","",B%d)' % (pn, pn))
    hand = next(p for p in range(S.K_POST1, pn) if tekst(k, 'C%d' % p) == 'Handmatig')
    qk = S.QCOLS[12]                     # een prognosekwartaal
    from openpyxl.utils import column_index_from_string as ci_, get_column_letter as L_
    ko_ = json.load(open(DEMO_WB.replace('.xlsm', '.opzet.json')))['opzet']['kosten']
    tk_, pk_, ha_ = ko_['totaalkol'], L_(ci_(ko_['status']) + 1), ko_['voorstel_start'] + 1
    ander = lambda: sum(waarde(k, '%s%d' % (c, ha_)) for c in S.COLS)       # hulprij: andere kosten per kwartaal
    pct = waarde(k, 'D%d' % pn) / (sum(waarde(k, 'D%d' % p) for p in range(S.K_POST1, pn + 1)) - waarde(k, 'D%d' % pn))
    voor, verw = waarde(k, '%s%d' % (tk_, vr)), waarde(k, 'E%d' % vr)
    ok('ABK (% van kosten): het % staat zichtbaar in AY (PEW post / PEW andere posten); totaal = % x alle andere kosten '
       '(incl. actuals)', abs(waarde(k, '%s%d' % (pk_, pn)) - pct) < 1e-9 and abs(voor - pct * ander()) < 1,
       '%% %.4f (verwacht %.4f) · totaal %.0f, %% x andere %.0f' % (waarde(k, '%s%d' % (pk_, pn)), pct, voor, pct * ander()))
    oud_h = k.getCellRangeByName('%s%d' % (qk, hand)).getFormula()
    k.getCellRangeByName('%s%d' % (qk, hand)).setValue(waarde(k, '%s%d' % (qk, hand)) + 1000000)
    bereken()
    na, qna = waarde(k, '%s%d' % (tk_, vr)), waarde(k, '%s%d' % (qk, vr))
    ok('ABK als %% van de andere kosten (demo): methode %s, +€1 mln op een andere post = +%% x €1 mln ABK (totaal), '
       'eigen actuals gelijk' % tekst(k, 'C%d' % pn),
       tekst(k, 'C%d' % pn) == '% van kosten' and abs((na - voor) - pct * 1000000) < 1 and abs(waarde(k, 'E%d' % vr) - verw) < 1,
       'ABK %.0f -> %.0f (verwacht +%.0f, %.2f%%)' % (voor, na, pct * 1000000, pct * 100))
    k.getCellRangeByName('%s%d' % (qk, hand)).setFormula(oud_h)
    pf_ = k.getCellRangeByName('%s%d' % (pk_, pn)).getFormula()
    k.getCellRangeByName('%s%d' % (pk_, pn)).setValue(0.06)
    bereken()
    vast = waarde(k, '%s%d' % (tk_, vr)), 0.06 * ander()
    k.getCellRangeByName('%s%d' % (pk_, pn)).setString('')
    bereken()
    leeg = waarde(k, '%s%d' % (tk_, vr)), pct * ander()
    k.getCellRangeByName('%s%d' % (pk_, pn)).setFormula(pf_)
    bereken()
    ok('ABK: getypt 6% -> totaal 6% x de andere kosten; leeg -> weer het PEW-%', abs(vast[0] - vast[1]) < 1 and abs(leeg[0] - leeg[1]) < 1,
       '6%%: %.0f / %.0f · leeg: %.0f / %.0f' % (vast + leeg))
    # verkoop vóór het kwartaal van de prijslijstexport telt niet mee
    c1 = p.getCellRangeByName('C1').getFormula()
    p.getCellRangeByName('C1').setFormula('=DATE(2026;11;4)')
    bereken()
    pct, status = waarde(o, '%s%d' % (S.CHK, S.tr(2) + 1)), tekst(o, '%s%d' % (S.STAT, S.tr(2) + 1))
    ok('verkoop vóór de exportdatum telt niet nog eens mee', pct < 0.999 and status.startswith('LET OP'),
       'verkocht %.1f%% · %s' % (pct * 100, status))
    p.getCellRangeByName('C1').setFormula(c1)
    # overlappende sleutels: elk bouwnummer bij één type
    c13 = tekst(p, 'C%d' % S.P_TYPE1)
    p.getCellRangeByName('C%d' % S.P_TYPE1).setString('*')
    bereken()
    a1, a2, tot = waarde(p, 'D%d' % S.P_TYPE1), waarde(p, 'D%d' % (S.P_TYPE1 + 1)), waarde(p, 'D%d' % (S.P_TYPE1 + S.NT))
    ok('overlappende sleutels (* en APP): geen dubbeltelling', (a1, a2, tot) == (53, 24, 77), '%d + %d = %d' % (a1, a2, tot))
    p.getCellRangeByName('C%d' % S.P_TYPE1).setString(c13)
    bereken()


def t_palet_werkbestand():
    """het werkbestand heeft hetzelfde palet als het PowerPoint-sjabloon (geen oude kleuren in grafieken en opmaak)"""
    import zipfile
    import pptx_v22
    oud = {}
    with zipfile.ZipFile(SJABLOON) as z:
        for n in z.namelist():
            if n.endswith('.xml') and n.startswith(('xl/charts/', 'xl/drawings/', 'xl/styles', 'xl/worksheets/sheet')):
                s = z.read(n).decode('utf-8', 'ignore').upper()
                for k in pptx_v22.PALET:
                    if re.search(r'(VAL|RGB)="(FF)?%s"' % k, s):
                        oud.setdefault(k, set()).add(n.split('/')[1])
    ok('werkbestand: zelfde palet als de slides (geen oude kleuren)', not oud,
       ', '.join('%s in %s' % (k, '/'.join(sorted(v))) for k, v in sorted(oud.items())))
    # Dashboard: vorige prognose geel, scenario rood, typekleuren (verkoop / transport en de legenda in Model)
    with zipfile.ZipFile(SJABLOON) as z:
        ch = [z.read(n).decode('utf-8') for n in z.namelist() if re.match(r'xl/charts/chart\d+\.xml$', n)]
    typen = [c for c in ch if 'g_vk_pct' in c and all(t in c for t in pptx_v22.TYPEN[:4])]
    vorig = [c for c in ch if re.search(r'Vorige prognose</c:v>.*?srgbClr val="%s"' % pptx_v22.VORIG_KL, c, re.S)]
    opd = [c for c in ch if 'g_vk_som_' in c and c.count('datalabelsRange>') == 4
           and ('PowerPoint!$IG$' in c or 'PowerPoint!$IH$' in c)]
    ok('Dashboard: opsomming boven de staaf en de percentagerij uit cellen (verkoop en transport)', len(opd) == 2,
       '%d grafieken' % len(opd))
    ok('Dashboard: vorige prognose geel, scenario rood, eigen kleuren per woningtype',
       typen and vorig and any('srgbClr val="%s"' % pptx_v22.SCEN_KL in c for c in vorig),
       '%d typegrafieken, %d met vorige prognose' % (len(typen), len(vorig)))


def t_as_en_reserve():
    """grafieken in € mln: de waarde-as met één decimaal (€0,5M / −€1,0M, geen twee keer −€1M) op het Dashboard en de dia;
    PEW-tabbladen: bij de commerciële / operationele reserve (onvoorzien) is een lagere waarde rood"""
    import zipfile
    from lxml import etree
    from pptx import Presentation
    with zipfile.ZipFile(SJABLOON) as z:
        ch = [z.read(n).decode('utf-8') for n in z.namelist() if re.match(r'xl/charts/chart\d+\.xml$', n)]
    import html
    asf = lambda x: [html.unescape(f) for f in re.findall(r'<c:valAx>.*?<c:numFmt formatCode="([^"]*)"', x, re.S)]
    dash = [asf(c) for c in ch if 'g_vsw_kwartaal' in c or 'g_voorfinanciering' in c]
    heel = [f for c in ch for f in asf(c) if '"0"M"' in f.split(';')[0]]
    p = Presentation(PPTX)
    dia = {sh.name: asf(etree.tostring(sh.chart._chartSpace).decode()) for sl in p.slides for sh in sl.shapes
           if sh.has_chart and sh.name in ('CF_GRAFIEK', 'VS_GRAFIEK', 'SC_GRAFIEK')}
    goed = lambda fs: fs and all('0.0"M"' in f.split(';')[0] and '0.0"M"' in f.split(';')[1] for f in fs[:1])
    ok('grafieken in € mln: waarde-as met één decimaal (Dashboard cashflow en scenario\'s, dia\'s CF, VS en SC)',
       len(dash) == 2 and all(goed(f) for f in dash) and not heel and len(dia) == 3 and all(goed(f) for f in dia.values()),
       'Dashboard %s · dia %s · nog hele miljoenen: %d' % ([f[:1] for f in dash], {k: v[:1] for k, v in dia.items()}, len(heel)))
    import openpyxl
    wb = openpyxl.load_workbook(SJABLOON)
    regels = {}
    for blad in ('2. Ontw PEW', '2B. Ontw PEW'):
        ws = wb[blad]
        regels[blad] = [(str(cf.sqref), r.formula[0], r.dxf.font.color.rgb if r.dxf and r.dxf.font and r.dxf.font.color else None)
                        for cf in ws.conditional_formatting for r in cf.rules if r.formula and 'reserve' in r.formula[0]]
    lab = wb['2. Ontw PEW']['C17'].value or ''
    ok('PEW-tabbladen: commerciële / operationele reserve lager = rood, hoger = groen (andere kosten: meer = rood)',
       'reserve' in lab.lower() and all(len(v) == 2 and any(f.startswith('IF(') and '<-0.5' in f.split(',')[-2] and kl.endswith('B91C1C')
                                                            for _, f, kl in v) for v in regels.values()),
       '%r · %s' % (lab, {k: [(q, kl) for q, _, kl in v] for k, v in regels.items()}))


def t_zonder_prijslijst():
    """leeg sjabloon, vroeg in het project: alleen de SKO, het aantal, een termijnschema en een planning (geen
    prijslijst): de aansluiting sluit (PEW = SKO, geen tegenboeking) en de omzet komt in de cashflow"""
    import tempfile
    import openpyxl
    from xlsxpkg import Package, Sheet, SST
    tmp = tempfile.mkdtemp(prefix='zonderpl_')
    k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
    controleer.testkopie(SJABLOON, k)
    pkg = Package(k)
    sst = SST(pkg.x('xl/sharedStrings.xml'))

    def zet(blad, cellen):
        part = pkg.sheet_part(blad)
        sh = Sheet(pkg.x(part), sst)
        for ref, v in cellen:
            sh.set_value(ref, v)
        pkg.put(part, sh.t)
    a, q = S.p_aans(1), S.QCOLS
    zet('Aansluiting opbrengsten', [('B%d' % S.P_TYPE1, 'Rijwoning'), ('N%d' % S.P_TYPE1, 10), ('B%d' % (a + 2), 600000),
                                    ('B%d' % (a + 3), 2900000), ('L%d' % (a + 2), 'T1'), ('M%d' % (a + 2), 0.5),
                                    ('L%d' % (a + 3), 'T2'), ('M%d' % (a + 3), 0.5)])
    zet('CF - opbrengsten', [('%s%d' % (q[4], S.plan(1, 1)), 10), ('%s%d' % (q[6], S.plan(1, 2)), 10),
                             ('%s%d' % (q[2], S.vk_rij(1)), 10), ('%s%d' % (q[3], S.tt_rij(1)), 10)])
    sst.finish()
    pkg.put('xl/sharedStrings.xml', sst.t)
    pkg.save(k2)
    controleer.doorrekenen(k2, d)
    wb = openpyxl.load_workbook(d, data_only=True)
    p, o = wb['Aansluiting opbrengsten'], wb['CF - opbrengsten']
    regels = [[p['%s%d' % (c, r)].value for c in 'BDGHJ'] for r in (a + 2, a + 3)]
    tot = next((o['D%d' % r].value for r in range(1, 80) if str(o['B%d' % r].value or '').startswith('Totaal opbrengsten type 1')), None)
    ok('zonder prijslijst: de SKO loopt door naar de aansluiting (PEW = SKO, Corr 0) en de cashflow',
       all(abs(b - d_) < 1 and abs(g) < 1 and abs(h - b) < 1 and j == 'OK' for b, d_, g, h, j in regels)
       and tot is not None and abs(tot - 3500000) < 1 and 'geen prijslijst' in str(p['E%d' % a].value),
       'opbrengsten type 1 %s (SKO 3500000), kop: %s' % (tot, p['E%d' % a].value))


def t_sko_invoer():
    """leeg sjabloon: SKO per woningtype met categorie, termijnschema met kwartalen na start bouw en een kostenbudget op
    Aansluiting opbrengsten -> planning, opbrengsten en kosten vanzelf; start bouw later -> alle termijnen schuiven mee"""
    import tempfile
    import openpyxl
    from xlsxpkg import Package, Sheet, SST
    from openpyxl.utils import column_index_from_string as ci_, get_column_letter as L_
    uitkomst = []
    for sb_q in (2, 3):
        tmp = tempfile.mkdtemp(prefix='sko_')
        k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
        controleer.testkopie(SJABLOON, k)
        pkg = Package(k)
        sst = SST(pkg.x('xl/sharedStrings.xml'))
        part = pkg.sheet_part('Aansluiting opbrengsten')
        sh = Sheet(pkg.x(part), sst)
        a = S.p_aans(1)
        cel = [('B%d' % S.P_TYPE1, 'Grondgebonden')]
        for i, (naam, n, von, grond, term) in enumerate((('Rij A', 6, 400000 * 1.21, 60000, 340000),
                                                          ('Rij B', 4, 500000 * 1.21, 80000, 420000))):
            r = S.SKO1 + i
            cel += [('%s%d' % (S.SKO['naam'], r), naam), ('%s%d' % (S.SKO['cat'], r), 1), ('%s%d' % (S.SKO['aantal'], r), n),
                    ('%s%d' % (S.SKO['von'], r), von), ('%s%d' % (S.SKO['grond'], r), grond), ('%s%d' % (S.SKO['termijnen'], r), term)]
        cel += [('%s%d' % (S.P_TERM_NAAM, a + 2), 'Start bouw'), ('%s%d' % (S.P_TERM_PCT, a + 2), 0.5),
                ('%s%d' % (S.P_TERM_NAAM, a + 3), 'Oplevering'), ('%s%d' % (S.P_TERM_PCT, a + 3), 0.5),
                ('%s%d' % (S.P_KBUDGET, a + 5), 3000000)]
        for ref, v in cel:
            sh.set_value(ref, v)
        pkg.put(part, sh.t)
        po = pkg.sheet_part('CF - opbrengsten')                # verkocht en getransporteerd (nodig voor de opbrengsten)
        so = Sheet(pkg.x(po), sst)
        so.set_value('D%d' % S.plan_inv(1), 'Q%d 2027' % sb_q)      # planning: start bouw en kw na start per termijn
        so.set_value('F%d' % S.plan(1, 1), 0)
        so.set_value('F%d' % S.plan(1, 2), 2)
        so.set_value('%s%d' % (S.QCOLS[2], S.vk_rij(1)), 10)
        so.set_value('%s%d' % (S.QCOLS[3], S.tt_rij(1)), 10)
        pkg.put(po, so.t)
        sst.finish()
        pkg.put('xl/sharedStrings.xml', sst.t)
        pkg.save(k2)
        controleer.doorrekenen(k2, d)
        wb = openpyxl.load_workbook(d, data_only=True)
        p, o, kk = wb['Aansluiting opbrengsten'], wb['CF - opbrengsten'], wb['CF - kosten']
        jaar = o['D3'].value
        kol = lambda key: L_(ci_(S.QCOLS[0]) + key - (jaar * 4 + 1))
        plan1 = {c: o['%s%d' % (c, S.plan(1, 1))].value for c in S.QCOLS if isinstance(o['%s%d' % (c, S.plan(1, 1))].value, (int, float)) and o['%s%d' % (c, S.plan(1, 1))].value}
        plan2 = {c: o['%s%d' % (c, S.plan(1, 2))].value for c in S.QCOLS if isinstance(o['%s%d' % (c, S.plan(1, 2))].value, (int, float)) and o['%s%d' % (c, S.plan(1, 2))].value}
        tot = next((o['D%d' % r].value for r in range(1, 80) if str(o['B%d' % r].value or '').startswith('Totaal opbrengsten type 1')), None)
        kos = kk['D%d' % S.k_aanneem(1)].value if hasattr(S, 'k_aanneem') else None
        uitkomst.append({'plan1': plan1, 'plan2': plan2, 'verwacht1': kol(2027 * 4 + sb_q), 'verwacht2': kol(2027 * 4 + sb_q + 2),
                         'aantal': p['S%d' % S.P_TYPE1].value, 'sko_grond': p['B%d' % (a + 2)].value, 'sko_aanneem': p['B%d' % (a + 3)].value,
                         'pew': p['H%d' % (a + 2 + len(S.P_REGELS))].value, 'status': p['J%d' % a].value, 'tot': tot,
                         'kosten': sum(v for c in S.COLS for v in [kk['%s%d' % (c, S.k_aanneem(1))].value] if isinstance(v, (int, float)))})
    u0, u1 = uitkomst
    sko = 6 * 400000 + 4 * 500000
    ok('SKO per woningtype → categorie: aantal, SKO, PEW en opbrengsten (zonder prijslijst)',
       u0['aantal'] == 10 and abs(u0['sko_grond'] - 680000) < 1 and abs(u0['sko_aanneem'] - 3720000) < 1
       and abs(u0['pew'] - sko) < 1 and u0['status'] == 'OK' and abs(u0['tot'] - sko) < 1,
       'aantal %s, grond %s, aanneemsom %s, PEW %s, %s, opbrengsten %s' % (u0['aantal'], u0['sko_grond'], u0['sko_aanneem'],
                                                                          u0['pew'], u0['status'], u0['tot']))
    ok('termijnen: kwartalen na start bouw → planning in het juiste kwartaal; start bouw later → alles schuift mee',
       u0['plan1'] == {u0['verwacht1']: 10} and u0['plan2'] == {u0['verwacht2']: 10}
       and u1['plan1'] == {u1['verwacht1']: 10} and u1['plan2'] == {u1['verwacht2']: 10} and u1['verwacht1'] != u0['verwacht1'],
       'Q2: %s / %s · Q3: %s / %s' % (u0['plan1'], u0['plan2'], u1['plan1'], u1['plan2']))
    ok('kosten: budget en % per termijn op Aansluiting opbrengsten → CF - kosten (aanneemsom)', abs(u0['kosten'] - 3000000) < 1,
       'aanneemsom kosten %s' % u0['kosten'])


def t_planning():
    """planning: start + oplevering verdeelt de termijnen gelijk, spreiding over kwartalen (totaal blijft gelijk), een type
    zonder eigen termijnschema volgt type 1; een onleesbare start bouw geeft een melding in kolom A"""
    import tempfile
    import openpyxl
    from xlsxpkg import Package, Sheet, SST
    from openpyxl.utils import column_index_from_string as ci_, get_column_letter as L_
    tmp = tempfile.mkdtemp(prefix='plan_')
    k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
    controleer.testkopie(SJABLOON, k)
    pkg = Package(k)
    sst = SST(pkg.x('xl/sharedStrings.xml'))
    part = pkg.sheet_part('Aansluiting opbrengsten')
    sh = Sheet(pkg.x(part), sst)
    a = S.p_aans(1)
    cel = [('B%d' % S.P_TYPE1, 'Rij'), ('B%d' % (S.P_TYPE1 + 1), 'Appartement'), ('B%d' % (S.P_TYPE1 + 2), 'Leeg')]
    for i, (naam, cat, n) in enumerate((('Rij A', 1, 10), ('App B', 2, 4), ('Fout C', 3, 2))):
        r = S.SKO1 + i
        cel += [('%s%d' % (S.SKO['naam'], r), naam), ('%s%d' % (S.SKO['cat'], r), cat), ('%s%d' % (S.SKO['aantal'], r), n),
                ('%s%d' % (S.SKO['von'], r), 400000 * 1.21), ('%s%d' % (S.SKO['grond'], r), 60000), ('%s%d' % (S.SKO['termijnen'], r), 340000)]
    for t, naam in enumerate(('Start bouw', 'Fundering', 'Ruwbouw', 'Oplevering'), 2):
        cel += [('%s%d' % (S.P_TERM_NAAM, a + t), naam), ('%s%d' % (S.P_TERM_PCT, a + t), 0.25)]
    a3 = S.p_aans(3)
    cel += [('%s%d' % (S.P_TERM_NAAM, a3 + 2), 'Alles'), ('%s%d' % (S.P_TERM_PCT, a3 + 2), 1)]
    for ref, v in cel:
        sh.set_value(ref, v)
    pkg.put(part, sh.t)
    po = pkg.sheet_part('CF - opbrengsten')
    so = Sheet(pkg.x(po), sst)
    for ref, v in (('D%d' % S.plan_inv(1), 'Q1 2027'), ('E%d' % S.plan_inv(1), 'q4 2027'), ('F%d' % S.plan_inv(1), 2),
                   ('D%d' % S.plan_inv(2), '2027 Q3'), ('D%d' % S.plan_inv(3), 'Q5 20x7')):
        so.set_value(ref, v)
    pkg.put(po, so.t)
    sst.finish()
    pkg.put('xl/sharedStrings.xml', sst.t)
    pkg.save(k2)
    controleer.doorrekenen(k2, d)
    wb = openpyxl.load_workbook(d, data_only=True)
    o = wb['CF - opbrengsten']
    jaar = o['D3'].value
    kol = lambda key: L_(ci_(S.QCOLS[0]) + key - (jaar * 4 + 1))
    rij = lambda r: {c: o['%s%d' % (c, r)].value for c in S.QCOLS if isinstance(o['%s%d' % (c, r)].value, (int, float)) and o['%s%d' % (c, r)].value}
    q = lambda j, kw: 2027 * 4 + kw + 4 * (j - 2027)
    t1 = [rij(S.plan(1, t)) for t in range(1, 5)]
    v1 = [{kol(q(2027, 1) + i): 5, kol(q(2027, 1) + i + 1): 5} for i in range(4)]
    ok('planning: start Q1 2027 + oplevering Q4 2027 → termijnen gelijk verdeeld; spreiding 2 kwartalen (5 + 5)',
       t1 == v1, '%s (verwacht %s)' % (t1, v1))
    t2 = [rij(S.plan(2, t)) for t in range(1, 5)]
    v2 = [{kol(q(2027, 3) + i): 4} for i in range(4)]
    ok('planning: type zonder eigen termijnschema volgt type 1 (namen, %, kwartalen) vanaf de eigen start bouw',
       t2 == v2 and o['B%d' % S.plan(2, 3)].value == 'Ruwbouw' and abs((o['C%d' % S.plan(2, 3)].value or 0) - 0.25) < 1e-9,
       '%s (verwacht %s), %s %s' % (t2, v2, o['B%d' % S.plan(2, 3)].value, o['C%d' % S.plan(2, 3)].value))
    a_pi = str(o['A%d' % S.plan_inv(3)].value or '')
    ok('planning: onleesbare start bouw → rode melding in kolom A van die rij', a_pi.startswith('FOUT') and 'start bouw' in a_pi, a_pi)


def t_naar_rato():
    """naar rato (parkeren zoals in het oude FO): opbrengsten en kosten van het type volgen die van de gekozen types"""
    import tempfile
    import openpyxl
    from xlsxpkg import Package, Sheet, SST
    tmp = tempfile.mkdtemp(prefix='rato_')
    k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
    controleer.testkopie(SJABLOON, k)
    pkg = Package(k)
    sst = SST(pkg.x('xl/sharedStrings.xml'))
    part = pkg.sheet_part('Aansluiting opbrengsten')
    sh = Sheet(pkg.x(part), sst)
    a1, a3 = S.p_aans(1), S.p_aans(3)
    cel = [('B%d' % S.P_TYPE1, 'Woning'), ('B%d' % (S.P_TYPE1 + 2), 'Parkeren')]
    for i, (naam, cat, n, von) in enumerate((('Woning', 1, 10, 400000), ('Parkeren', 3, 1, 600000))):
        r = S.SKO1 + i
        cel += [('%s%d' % (S.SKO['naam'], r), naam), ('%s%d' % (S.SKO['cat'], r), cat), ('%s%d' % (S.SKO['aantal'], r), n),
                ('%s%d' % (S.SKO['von'], r), von * 1.21), ('%s%d' % (S.SKO['grond'], r), von * 0.2), ('%s%d' % (S.SKO['termijnen'], r), von * 0.8)]
    for t, (naam, pct) in enumerate((('Start bouw', 0.3), ('Ruwbouw', 0.4), ('Oplevering', 0.3)), 2):
        cel += [('%s%d' % (S.P_TERM_NAAM, a1 + t), naam), ('%s%d' % (S.P_TERM_PCT, a1 + t), pct)]
    cel += [('%s%d' % (S.P_KBUDGET, a1 + 5), 3000000), ('%s%d' % (S.P_KBUDGET, a3 + 5), 500000),
            ('%s%d' % (S.P_RATO, a3 + 7), 'naar rato'), ('%s%d' % (S.P_RATO_TYPES, a3 + 7), '1')]
    for ref, v in cel:
        sh.set_value(ref, v)
    pkg.put(part, sh.t)
    po = pkg.sheet_part('CF - opbrengsten')
    so = Sheet(pkg.x(po), sst)
    so.set_value('D%d' % S.plan_inv(1), 'Q1 2027')
    so.set_value('E%d' % S.plan_inv(1), 'Q1 2028')
    for c, n in zip(S.QCOLS[2:7], (2, 2, 2, 2, 2)):
        so.set_value('%s%d' % (c, S.vk_rij(1)), n)
        so.set_value('%s%d' % (c, S.tt_rij(1)), n)
    for c in S.QCOLS[4:6]:              # parkeren: eigen planning en transport die niets mogen doen
        so.set_value('%s%d' % (c, S.vk_rij(3)), 1 if c == S.QCOLS[4] else None)
    pkg.put(po, so.t)
    sst.finish()
    pkg.put('xl/sharedStrings.xml', sst.t)
    pkg.save(k2)
    controleer.doorrekenen(k2, d)
    wb = openpyxl.load_workbook(d, data_only=True)
    o, kk = wb['CF - opbrengsten'], wb['CF - kosten']
    rij = lambda ws, r: {c: ws['%s%d' % (c, r)].value or 0 for c in S.COLS}
    t1, t3 = rij(o, S.tr(1) + 8), rij(o, S.tr(3) + 8)
    s1, s3 = sum(t1.values()), sum(t3.values())
    tot3 = 600000
    ok_o = abs(s3 - tot3) < 1 and s1 > 0 and all(abs(t3[c] - tot3 * t1[c] / s1) < 1 for c in S.COLS)
    ok('naar rato: opbrengsten parkeren volgen type 1 per kwartaal (totaal blijft gelijk)', ok_o,
       'parkeren %.0f, kwartalen %s' % (s3, {c: round(v) for c, v in t3.items() if v}))
    k1, k3 = rij(kk, S.k_aanneem(1)), rij(kk, S.k_aanneem(3))
    sk1, sk3 = sum(k1.values()), sum(k3.values())
    ok('naar rato: kosten parkeren volgen de aanneemsom-kosten van type 1', abs(sk3 - 500000) < 1 and sk1 > 0
       and all(abs(k3[c] - 500000 * k1[c] / sk1) < 1 for c in S.COLS), 'kosten %.0f' % sk3)


def t_per_bouwnummer():
    """FO per bouwnummer: opbrengsten = som van de bouwnummers; later transport schuift precies dat bouwnummer; een latere
    start bouw schuift alleen de termijnen van die planning; geen foutwaarden"""
    import tempfile
    import openpyxl
    import per_bouwnummer as PB
    from xlsxpkg import Package, Sheet, SST
    from openpyxl.utils import get_column_letter as L_
    bron = os.path.join(OUT, 'FO_werkbestand_bouwnummer.xlsm')
    tmp = tempfile.mkdtemp(prefix='bn_')
    uitkomst = {}
    for variant in ('basis', 'later', 'start'):
        k, k2, d = (os.path.join(tmp, '%s_%s' % (variant, x)) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
        controleer.testkopie(bron, k)
        pkg = Package(k)
        sst = SST(pkg.x('xl/sharedStrings.xml'))
        zet = {}
        st = Sheet(pkg.x(pkg.sheet_part('Start')), sst)
        st.set_value('F8', 2026 * 4 + 4)
        pkg.put(pkg.sheet_part('Start'), st.t)
        pl = Sheet(pkg.x(pkg.sheet_part(PB.SH_PL)), sst)
        for j, (n, p) in enumerate((('Start bouw', .1), ('Casco', .4), ('Dicht', .4), ('Oplevering', .1))):
            pl.set_value('%s%d' % (PB.A_NAAM[1], PB.A1 + j), n)
            pl.set_value('%s%d' % (PB.A_PCT[1], PB.A1 + j), p)
        for j, (n, p) in enumerate((('Start', .5), ('Einde', .5))):
            pl.set_value('%s%d' % (PB.A_NAAM[2], PB.A1 + j), n)
            pl.set_value('%s%d' % (PB.A_PCT[2], PB.A1 + j), p)
        for p_, (s_, o_) in enumerate((('Q1 2027', 'Q4 2027'), ('Q3 2027' if variant != 'start' else 'Q1 2028', 'Q2 2028')), 1):
            pl.set_value('C%d' % (PB.B1 + p_ - 1), 'Verdieping %d' % p_)
            pl.set_value('D%d' % (PB.B1 + p_ - 1), s_)
            pl.set_value('E%d' % (PB.B1 + p_ - 1), o_)
        pkg.put(pkg.sheet_part(PB.SH_PL), pl.t)
        bn = Sheet(pkg.x(pkg.sheet_part('Bouwnummers')), sst)
        tot = 0
        for i in range(12):
            r = S.P_BN1 + i
            von = 400000 + 20000 * i
            vals = {'A': 'BN %02d' % (i + 1), 'I': 'Te koop', 'J': 0, 'K': von * 0.2, 'L': von * 0.8, 'N': 0, 'P': 0,
                    'Q': 0, 'R': 0, 'S': 0, PB.BN['verdeling']: 1 if i < 8 else 2, PB.BN['planning']: 1 if i < 6 else 2,
                    PB.BN['verkocht']: 'Q%d 2027' % (i % 4 + 1)}
            if variant == 'later' and i == 11:
                vals[PB.BN['transport']] = 'Q2 2028'
            for c, v in vals.items():
                bn.set_value('%s%d' % (c, r), v)
            tot += von
        pkg.put(pkg.sheet_part('Bouwnummers'), bn.t)
        sst.finish()
        pkg.put('xl/sharedStrings.xml', sst.t)
        pkg.save(k2)
        controleer.doorrekenen(k2, d)
        wb = openpyxl.load_workbook(d, data_only=True)
        o = wb['CF - opbrengsten']
        rij = lambda r: [o['%s%d' % (c, r)].value or 0 for c in S.COLS]
        fouten = [('%s!%s' % (ws.title, c.coordinate)) for ws in wb.worksheets if ws.sheet_state == 'visible'
                  for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('#')
                  and c.value[1:4] in ('VAL', 'REF', 'NAM', 'DIV', 'N/A', 'NUM')]
        uitkomst[variant] = {'tot': sum(rij(S.TOT)), 'verwacht': tot, 'grond': rij(S.eu_rij(1, 0)),
                             'termijnen': [sum(x) for x in zip(*[rij(S.eu_rij(1, j)) for j in range(1, 5)])],
                             'fouten': fouten, 'p1': [rij(S.eu_rij(1, j)) for j in range(1, 5)]}
    b, l, s_ = uitkomst['basis'], uitkomst['later'], uitkomst['start']
    ok('FO per bouwnummer: totaal opbrengsten = som van de bouwnummers, geen foutwaarden',
       abs(b['tot'] - b['verwacht']) < 1 and not b['fouten'], 'totaal %.0f, verwacht %.0f, fouten %s' % (b['tot'], b['verwacht'], b['fouten'][:4]))
    i28 = 1 + (2028 * 4 + 2) - (2026 * 4 + 1)          # kolom Q2 2028 (G = t/m nu, H = Q1 2026)
    verschil_grond = [y - x for x, y in zip(b['grond'], l['grond'])]
    von12 = 400000 + 20000 * 11
    ok('FO per bouwnummer: later transport schuift precies dat bouwnummer (grond en termijnen tot dan)',
       abs(sum(verschil_grond)) < 1 and abs(verschil_grond[i28] - von12 * 0.2) < 1 and abs(l['tot'] - b['tot']) < 1,
       'grond Q2 2028 +%.0f (verwacht %.0f), totaal gelijk %s' % (verschil_grond[i28], von12 * 0.2, abs(l['tot'] - b['tot']) < 1))
    ok('FO per bouwnummer: latere start bouw van planning 2 schuift de termijnen (en het transport niet vóór start bouw); totaal gelijk',
       abs(s_['tot'] - b['tot']) < 1 and s_['termijnen'] != b['termijnen'],
       'totaal %.0f / %.0f' % (s_['tot'], b['tot']))


def t_dump_sko():
    """check prijslijst-dump <-> SKO (excl. btw): gelijk = OK, aanneemsom 10.000 hoger in de dump = LET OP, ook op Start"""
    import tempfile
    import openpyxl
    from xlsxpkg import Package, Sheet, SST
    uit = {}
    for variant, extra in (('gelijk', 0), ('meer', 10000)):
        tmp = tempfile.mkdtemp(prefix='dsko_')
        k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
        controleer.testkopie(SJABLOON, k)
        pkg = Package(k)
        sst = SST(pkg.x('xl/sharedStrings.xml'))
        a = S.p_aans(1)
        sh = Sheet(pkg.x(pkg.sheet_part('Aansluiting opbrengsten')), sst)
        sh.set_value('B%d' % S.P_TYPE1, 'Rij')
        sh.set_value('B%d' % (a + 2 + S.P_REGELS.index('Grond + Ontwikkelkosten')), 2 * 100000)
        sh.set_value('B%d' % (a + 2 + S.P_REGELS.index('Kadastrale kosten')), 2 * 1000)
        sh.set_value('B%d' % (a + 2 + S.P_REGELS.index('Aanneemsom')), 2 * 300000)
        pkg.put(pkg.sheet_part('Aansluiting opbrengsten'), sh.t)
        dp = Sheet(pkg.x(pkg.sheet_part('Prijslijst dump')), sst)
        for i in range(2):
            r = 2 + i
            dp.set_value('A%d' % r, i + 1)
            dp.set_value('B%d' % r, 101000 * 1.21)
            dp.set_value('C%d' % r, 300000 * 1.21 + (extra * 1.21 if i == 0 else 0))
        pkg.put(pkg.sheet_part('Prijslijst dump'), dp.t)
        sst.finish()
        pkg.put('xl/sharedStrings.xml', sst.t)
        pkg.save(k2)
        controleer.doorrekenen(k2, d)
        wb = openpyxl.load_workbook(d, data_only=True)
        p, st = wb['Aansluiting opbrengsten'], wb['Start']
        r = next(r for r in range(20, 60) if str(st['B%d' % r].value or '').startswith('Prijslijst-dump'))
        uit[variant] = (p['Q4'].value, p['Q5'].value, p['R6'].value, st['D%d' % r].value, st['C%d' % r].value)
    g, m = uit['gelijk'], uit['meer']
    ok('dump ↔ SKO: gelijk = OK; aanneemsom 10.000 hoger in de dump = LET OP (Aansluiting en Start)',
       abs(g[0]) < 1 and abs(g[1]) < 1 and g[2] == 'OK' and g[3] == 'OK'
       and abs(m[1] - 10000) < 1 and str(m[2]).startswith('LET OP') and m[3] == 'LET OP',
       'gelijk %s · meer %s' % (g, m))


def t_daeb_dia2():
    """DAEB-blok op CF - opbrengsten: het model herkent de DAEB-woningen (aantal en levering), dia 2 noemt koop en DAEB apart"""
    import tempfile
    import openpyxl
    from xlsxpkg import Package, Sheet, SST
    tmp = tempfile.mkdtemp(prefix='daeb_')
    k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
    controleer.testkopie(SJABLOON, k)
    pkg = Package(k)
    sst = SST(pkg.x('xl/sharedStrings.xml'))
    st_ = Sheet(pkg.x(pkg.sheet_part('Start')), sst)
    st_.set_value('F8', 2026 * 4 + 4)
    pkg.put(pkg.sheet_part('Start'), st_.t)
    sh = Sheet(pkg.x(pkg.sheet_part('Aansluiting opbrengsten')), sst)
    sh.set_value('B%d' % S.P_TYPE1, 'Koop')
    sh.set_value('%s%d' % (S.P_HAND['aantal'], S.P_TYPE1), 30)
    sh.set_value('%s%d' % (S.P_HAND['grond'], S.P_TYPE1), 3000000)
    sh.set_value('%s%d' % (S.P_HAND['aanneemkao'], S.P_TYPE1), 9000000)
    pkg.put(pkg.sheet_part('Aansluiting opbrengsten'), sh.t)
    o = Sheet(pkg.x(pkg.sheet_part('CF - opbrengsten')), sst)
    o.set_value('C%d' % (S.DAEB_KOP - 3), 'AK fee')
    o.set_value('E%d' % (S.DAEB_KOP - 3), 2000000)
    o.set_value('B%d' % (S.DAEB_KOP + 1), 'AK fee')
    for i, c in enumerate(S.QCOLS[4:8]):
        o.set_value('%s%d' % (c, S.DAEB_KOP + 1), 500000)
    o.set_value('D%d' % S.DAEB_AANTAL, 20)
    o.set_value('%s%d' % (S.QCOLS[7], S.DAEB_VERKOOP), 20)
    for c, n in zip(S.QCOLS[4:7], (10, 10, 10)):
        o.set_value('%s%d' % (c, S.vk_rij(1)), n)
        o.set_value('%s%d' % (c, S.tt_rij(1)), n)
    pkg.put(pkg.sheet_part('CF - opbrengsten'), o.t)
    sst.finish()
    pkg.put('xl/sharedStrings.xml', sst.t)
    pkg.save(k2)
    controleer.doorrekenen(k2, d)
    wb = openpyxl.load_workbook(d, data_only=True)
    m, pp = wb['Model'], wb['PowerPoint']
    tekst = {str(pp['F%d' % r].value): str(pp['D%d' % r].value) for r in range(7, 200) if pp['F%d' % r].value}
    ok('DAEB-blok: het model telt de DAEB-woningen (Woningen DAEB) en dia 2 noemt koop en DAEB apart',
       m['BY135'].value == 20 and 'koop + 20 DAEB' in tekst.get('KPI7_SUB', '') and 'koopwoningen' in tekst.get('KPI6_SUB', ''),
       'DAEB %s, totaal %s · %s · %s' % (m['BY135'].value, m['BY39'].value, tekst.get('KPI7_SUB'), tekst.get('KPI6_SUB')))


def t_gedeelde_formules():
    """het sjabloon bewaart doorgetrokken formules als gedeelde formule (kleiner, sneller openen); de opbouw klopt"""
    import zipfile
    from xlsxpkg import M, parse, split_ref, col2num
    n_kind = n_bron = groot = 0
    fout = []
    with zipfile.ZipFile(SJABLOON) as z:
        for n in z.namelist():
            if not re.match(r'xl/worksheets/sheet\d+\.xml$', n):
                continue
            b = z.read(n)
            groot += len(b)
            bron, kind = {}, []
            for f in parse(b).iter(M + 'f'):
                if f.get('t') != 'shared':
                    continue
                cel = f.getparent().get('r')
                if f.get('ref'):
                    if f.get('si') in bron or not f.text:
                        fout.append('%s %s: bron dubbel of zonder tekst' % (n, cel))
                    bron[f.get('si')] = f.get('ref')
                else:
                    kind.append((f.get('si'), cel))
            for si, cel in kind:
                if si not in bron:
                    fout.append('%s %s: geen bron' % (n, cel))
                    continue
                (k1, r1), (k2, r2) = (split_ref(x) for x in bron[si].split(':'))
                k, r = split_ref(cel)
                if not (col2num(k1) <= col2num(k) <= col2num(k2) and r1 <= r <= r2):
                    fout.append('%s %s: buiten het bereik %s' % (n, cel, bron[si]))
            n_kind += len(kind)
            n_bron += len(bron)
    ok('sjabloon: formules per cel uitgeschreven (gedeeld opslaan staat uit: werkte niet in Excel)',
       n_kind < 1000 and not fout,
       '%d cellen in %d reeksen, werkbladen %.1f MB, bestand %.2f MB%s' % (n_kind, n_bron, groot / 1e6, os.path.getsize(SJABLOON) / 1e6,
                                                                        '; ' + '; '.join(fout[:3]) if fout else ''))


def t_dianummers():
    """de teksten in het werkbestand noemen geen verouderde dianummers (sinds v22 is dia 4 nieuw)"""
    import openpyxl                      # de cellen zelf (in sharedStrings blijven vervangen teksten ongebruikt staan)
    wb = openpyxl.load_workbook(SJABLOON, read_only=True)
    sst = '\n'.join(str(c) for ws in wb.worksheets for rij in ws.iter_rows(values_only=True) for c in rij
                    if isinstance(c, str))
    oud = [t for t in ('dia 1 en 10', 'dia 4 en Update PEW', 'kopie van dia 8', 'kopie van dia 9', 'Dashboard en dia 5', 'DIA 10') if t in sst]
    ok('werkbestand: geen verouderde dianummers in de teksten', not oud, ', '.join(oud))


def t_dia3_realisatie():
    """dia 3: grijs vlak 'gerealiseerd t/m' achter de cashflowgrafiek, tekenvlak vast en gelijk aan de macro"""
    from pptx import Presentation
    import pptx_v22
    pres = Presentation(PPTX)
    s = pres.slides[2]
    namen = [sh.name for sh in s.shapes]
    g = next(sh for sh in s.shapes if sh.name == 'CF_GRAFIEK')
    C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    ml = g.chart._chartSpace.find(C + 'chart/' + C + 'plotArea/' + C + 'layout/' + C + 'manualLayout')
    xywh = tuple(float(ml.find(C + t).get('val')) for t in 'xywh') if ml is not None else None
    vba = open(os.path.join(ROOT, 'vba', 'CashflowNaarPowerPoint.bas'), encoding='cp1252').read()
    cx = float(re.search(r'CF_PLOT_X As Double = ([\d.]+)', vba).group(1))
    cw = float(re.search(r'CF_PLOT_W As Double = ([\d.]+)', vba).group(1))
    ok('dia 3: grijs vlak gerealiseerd achter de grafiek, tekenvlak vast en gelijk aan de macro',
       'CF_REALISATIE' in namen and 'CF_REAL_LBL' in namen and namen.index('CF_REALISATIE') < namen.index('CF_GRAFIEK')
       and xywh == pptx_v22.CF_PLOT and (cx, cw) == (pptx_v22.CF_PLOT[0], pptx_v22.CF_PLOT[2]) and 'SchikGrafiekCF shp' in vba,
       'vormen %s, tekenvlak %s, macro %s' % ([n for n in namen if n.startswith('CF_REAL')], xywh, (cx, cw)))


def t_weinig_tekst():
    """rustig FO: geen lange uitlegteksten op de tabbladen (die staan in de Handleiding); elk '?' wijst naar een gevulde regel
    van de Handleiding; het stappenplan staat niet meer op Start"""
    import openpyxl
    import handleiding as H
    wb = openpyxl.load_workbook(SJABLOON)
    lang = []
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible' or ws.title in ('Handleiding', 'FO - vorig', 'FO - huidig', 'FO - actuals', 'Prijslijst dump'):
            continue
        r1, r2 = H.BEHOUD_RIJEN.get('Start' if ws.title == 'Start' else '', (0, -1))
        for rij in ws.iter_rows():
            for c in rij:
                if isinstance(c.value, str) and not c.value.startswith('=') and len(c.value) > H.GRENS \
                        and not c.value.startswith(H.BESCHERMD) \
                        and not (r1 <= c.row <= r2) and not ws.row_dimensions[c.row].hidden:
                    lang.append('%s!%s' % (ws.title, c.coordinate))
    hl = wb['Handleiding']
    fout = []
    n = 0
    for ws in wb.worksheets:
        for rij in ws.iter_rows():
            for c in rij:
                m = re.match(r'=HYPERLINK\("#Handleiding!B(\d+)","\?"\)', str(c.value or ''))
                if m:
                    n += 1
                    r = int(m.group(1))
                    if not (hl['B%d' % r].value or hl['C%d' % r].value):
                        fout.append('%s!%s' % (ws.title, c.coordinate))
    start = wb['Start']
    stappen = [c.coordinate for rij in start.iter_rows() for c in rij
               if isinstance(c.value, str) and re.match(r'^\d+\.\s+Klik', c.value) and not start.row_dimensions[c.row].hidden]
    ok('rustig FO: geen lange teksten op de tabbladen, ?-links naar de Handleiding, stappenplan in de Handleiding',
       not lang and not fout and n > 20 and not stappen,
       '%d lang %s · %d ?-links, %d zonder doel %s · stappen op Start %s' % (len(lang), lang[:4], n, len(fout), fout[:3], stappen))


def t_bereik_en_totaal():
    """grafiekbereik van het Dashboard werkt door in de blokken voor PowerPoint; totaalrij verkoop/transport; afgesloten
    kwartaal = huidig kwartaal - 1"""
    import tempfile
    import openpyxl
    from openpyxl.utils import column_index_from_string as ci
    from xlsxpkg import Package, Sheet, SST
    tmp = tempfile.mkdtemp(prefix='bereik_')
    k, k2, d = (os.path.join(tmp, x) for x in ('k.xlsm', 'k2.xlsm', 'd.xlsx'))
    controleer.testkopie(DEMO_WB, k)
    pkg = Package(k)
    part, sst = pkg.sheet_part('Dashboard'), SST(pkg.x('xl/sharedStrings.xml'))
    sh = Sheet(pkg.x(part), sst)
    for ref, v in (('W89', 2026), ('X89', 3), ('W90', 2027), ('X90', 4)):
        sh.set_value(ref, v)
    pkg.put(part, sh.t)
    sst.finish()
    pkg.put('xl/sharedStrings.xml', sst.t)
    pkg.save(k2)
    controleer.doorrekenen(k2, d)
    wb = openpyxl.load_workbook(d, data_only=True)
    m, pp, st = wb['Model'], wb['PowerPoint'], wb['Start']
    hh = [pp.cell(r, ci('HH')).value for r in range(8, 68)]
    gevuld = [x for x in hh if x not in (None, '')]
    ok('grafiekbereik Q3 2026 t/m Q4 2027: het cashflowblok voor PowerPoint heeft die 6 kwartalen',
       m['BY338'].value == 6 and len(gevuld) == 6 and gevuld[0] == 'Q3' and gevuld[-1] == 'Q4', '%s rijen: %s' % (len(gevuld), gevuld))
    tot = [pp.cell(8, ci('ER') + 1 + i).value for i in range(10)]
    som = sum(x for x in tot if isinstance(x, (int, float)))
    ok('verkoop en transport: totaalrij = alle woningen per type', pp['ER8'].value == 'Totaal' and som == m['BY39'].value > 0
       and m['BY339'].value == m['BY132'].value + 1, 'totaal %s' % som)
    verw = ' + '.join('%g' % x for x in tot if isinstance(x, (int, float)) and x > 0)
    rij = [(pp['FR%d' % r].value, pp['IG%d' % r].value, m['BO%d' % (r - 1)].value) for r in range(9, 69)
           if isinstance(pp['FS%d' % r].value, (int, float))]
    ok('verkoop en transport: percentagerij (vaste hoogte, tekst = cumulatief %)', rij and all(
        t == '%d%%' % round(p * 100) for p, t, _ in rij) and all(abs(pp['FS%d' % r].value - 1.12) < 1e-9 for r in range(9, 69)
                                                                   if isinstance(pp['FS%d' % r].value, (int, float))),
       '%d kwartalen, bijv. %s' % (len(rij), [t for _, t, _ in rij][:4]))
    ok('verkoop en transport: opsomming boven de staaf (Dashboard), bijv. totaalrij', pp['IC8'].value == verw
       and pp['IE8'].value == som, '%r (verwacht %r), hoogte %s' % (pp['IC8'].value, verw, pp['IE8'].value))
    # tijdassen: bouwtermijnen t/m het jaar van de laatste termijn; verkoop/transport t/m Q4 van het laatste transport
    laatste = max([x for x in (m.cell(r, ci('GK')).value for r in range(8, 141)) if isinstance(x, (int, float)) and x < 99999] or [0])
    ok('bouwtermijnen: de tijdas stopt aan het eind van het jaar van de laatste termijn', laatste > 0
       and m['BY99'].value == ((laatste - 1) // 4 + 1) * 4 + 1, 'laatste termijn %s, as tot %s' % (laatste, m['BY99'].value))
    vp = [pp.cell(r, ci('ER')).value for r in range(9, 69)]
    vp = [x for x in vp if x not in (None, '')]
    ok('verkoop en transport: de as stopt in Q4 van het jaar van het laatste transport', vp and str(vp[-1]).startswith('Q4')
       and m['BY340'].value <= m['BY132'].value, '%d kwartalen, laatste %s' % (len(vp), vp[-1] if vp else ''))
    # tabblad Aansluiting opbrengsten (was Prijslijst); CF-overzicht onderaan beide CF-tabbladen
    ok('tabblad Prijslijst heet Aansluiting opbrengsten (Prijslijst dump blijft)', 'Aansluiting opbrengsten' in wb.sheetnames
       and 'Prijslijst' not in wb.sheetnames and 'Prijslijst dump' in wb.sheetnames)
    inv = wb['Invoer']
    tot = next(r for r in range(8, 120) if inv.cell(r, 3).value == 'Totaal')
    goed = []
    for blad in ('CF - opbrengsten', 'CF - kosten'):
        ws = wb[blad]
        R = next(r for r in range(2, ws.max_row + 1) if str(ws.cell(r, 2).value or '').startswith('CASHFLOW · ZO WORDT'))
        o_, k_, c_ = (ws.cell(R + i, 4).value for i in (5, 6, 8))
        e_, f_ = ws.cell(R + 5, 5).value, ws.cell(R + 5, 6).value
        goed.append(abs(o_ - inv.cell(tot, 6).value) < 1 and abs(k_ - inv.cell(tot, 4).value) < 1
                    and abs(c_ - m['BY20'].value) < 1 and abs(e_ + f_ - o_) < 1 and ws.cell(R + 10, 4).value == 'OK')
    ok('CF-overzicht onderaan beide CF-tabbladen: totalen = Invoer, eindsaldo = Model, actuals + prognose = totaal, PEW OK',
       all(goed), str(goed))
    # RESULTAAT: delta = huidig - vorig (een stijging is positief), % in procentpunten; dia 2: t/m het jaar van de laatste cijfers
    p2 = wb['2. Ontw PEW']
    ok('RESULTAAT: delta huidig − vorig en % in procentpunten', abs(p2['H29'].value - (p2['G29'].value - p2['F29'].value)) < 0.01
       and abs(p2['H30'].value - (p2['G30'].value - p2['F30'].value) * 100) < 0.001, '%s / %s' % (p2['H29'].value, p2['H30'].value))
    kc = [pp.cell(r, ci('GZ')).value for r in range(8, 68)]
    ok('grafiek dia 2: t/m Q4 van het jaar van de laatste opbrengsten of kosten', 0 < m['BY341'].value <= m['BY8'].value
       and sum(1 for x in kc if isinstance(x, (int, float))) == m['BY341'].value, 'BY341 = %s' % m['BY341'].value)
    # verkoop en transport: één tabel per type; t/m nu uit de Salesforce-status
    import standaard_fo as S
    ob = wb['CF - opbrengsten']
    dump = wb['Prijslijst dump']
    sts = [str(dump.cell(r, 7).value or '').strip().lower() for r in range(2, dump.max_row + 1)]
    sf_t = sum(1 for x in sts if x.startswith('getransporteer'))          # Getransporteerd of Getransporteert
    sf_v = sf_t + sts.count('verkocht')                                   # In optie / Te koop tellen niet als verkocht
    tv, tt = ob['D%d' % S.VK_TOT].value, ob['D%d' % S.TT_TOT].value
    ok('verkoop en transport: één tabel per type, t/m nu uit Salesforce (verkocht en getransporteerd)',
       str(ob['B%d' % S.VK].value).startswith('VERKOOP EN TRANSPORT') and str(ob['B%d' % S.vk_rij(1)].value).endswith('verkocht')
       and 'getransporteerd' in str(ob['B%d' % S.tt_rij(1)].value) and tv == sf_v and tt == sf_t
       and ob['G%d' % S.TT_TOT].value == tt, 'verkocht %s (SF %s), getransporteerd %s (SF %s)' % (tv, sf_v, tt, sf_t))
    # 2B. Ontw PEW: A+B vorig/huidig = 2. Ontw PEW
    pw, pb = wb['2. Ontw PEW'], wb['2B. Ontw PEW']
    ok('2B. Ontw PEW: vorig, huidig en FD gelijk aan 2. Ontw PEW', all(abs((pb['%s20' % a].value or 0) - (pw['%s20' % b].value or 0)) < 0.01
       for a, b in (('E', 'E'), ('H', 'F'), ('I', 'G'))) and abs(pb['I20'].value) > 0, '%s' % pb['I20'].value)
    import zipfile
    with zipfile.ZipFile(SJABLOON) as z:
        wbx = z.read('xl/workbook.xml').decode('utf-8')
    namen = re.findall(r'<definedName name="(g_(?:vk_\w+|v\d+|t\d+))"[^>]*>([^<]*)<', wbx)
    ok('Dashboard: de grafieken verkoop en transport lezen het blok met de totaalrij', len(namen) >= 30
       and all(t.startswith('OFFSET(PowerPoint!$') and 'BY$339' in t for _, t in namen), '%d namen' % len(namen))
    ok('Start: afgesloten t/m = het kwartaal voor het huidige kwartaal', st['F8'].value and st['F12'].value == st['F8'].value - 1,
       '%s / %s' % (st['E8'].value, st['E12'].value))


def t_export(lo, export=None):
    """de ruwe SAP-export (een rij lager, een kolom naar links, bedragen als Nederlandse tekst, nullen leeg) wordt bij het
    inlezen omgezet naar de vaste indeling; een export die al goed staat blijft ongewijzigd"""
    kopie = os.path.join(lo.tmp, 'export.xlsm')
    controleer.testkopie(DEMO_WB, kopie)
    doc = lo.open(kopie, macros=True)
    try:
        sh = doc.Sheets.getByName('FO - huidig')
        pew = doc.Sheets.getByName('2. Ontw PEW')
        doc.calculateAll()
        n = 0
        for r in range(400):
            if any(sh.getCellByPosition(c, r).getString() for c in range(21)):
                n = r + 1
        bereik = sh.getCellRangeByPosition(0, 0, 20, n + 1)
        orig = [list(rij) for rij in bereik.getDataArray()]
        pew0 = [pew.getCellByPosition(6, r).getValue() for r in (19, 26)]
        # al goed: ongewijzigd
        bereik.setDataArray(tuple(tuple(r) for r in orig))
        m0 = lo.macro(doc, 'ExportNormaliserenTest', ('FO - huidig',))
        na0 = [list(rij) for rij in bereik.getDataArray()]
        ok('export in de vaste indeling: blijft ongewijzigd', not m0 and na0 == orig, m0 or '')

        def nl(v):
            t = ('%.2f' % abs(v)) if abs(v - round(v)) > 0.004 else '%d' % round(abs(v))
            heel, _, dec = t.partition('.')
            heel = '.'.join([heel[max(0, i - 3):i] for i in range(len(heel), 0, -3)][::-1])
            return ('-' if v < 0 else '') + heel + (',' + dec if dec else '')
        ruw = [[''] * 21 for _ in range(n + 2)]
        for r in range(n):
            for c in range(21):
                v = orig[r][c]
                if v == '' or (r > 14 and c == 0):
                    continue
                if r > 14 and 10 <= c <= 18 and isinstance(v, float):
                    v = nl(v) if abs(v) > 0.004 else ''
                elif isinstance(v, float) and r < 14:
                    v = '%d' % v
                c2 = 0 if (r <= 14 and c == 0) else c - 1
                ruw[r + 1][c2] = v
        bereik.setDataArray(tuple(tuple(r) for r in ruw))
        m1 = lo.macro(doc, 'ExportNormaliserenTest', ('FO - huidig',))
        doc.calculateAll()
        na = [list(rij) for rij in bereik.getDataArray()]
        fout = []
        for r in range(n):
            for c in range(21):
                a, b = orig[r][c], na[r][c]
                if r <= 14 and c == 1:
                    continue
                if isinstance(a, float) or (isinstance(b, float) and a == ''):
                    gelijk = isinstance(a or 0, (int, float)) and isinstance(b or 0, (int, float)) and abs((a or 0) - (b or 0)) < 0.006
                else:
                    gelijk = a == b
                if not gelijk:
                    fout.append('%s%d: %r -> %r' % (chr(65 + c), r + 1, a, b))
        pew1 = [pew.getCellByPosition(6, r).getValue() for r in (19, 26)]
        ok('ruwe SAP-export: omgezet naar de vaste indeling (kopregel rij 15, periode E4, bedragen als getal)',
           m1 and not fout and sh.getCellByPosition(0, 14).getString().startswith('Business'), (m1 or '') + ' ' + '; '.join(fout[:4]))
        ok('ruwe SAP-export: PEW op 2. Ontw PEW gelijk aan voor het omzetten', all(abs(x - y) < 0.01 for x, y in zip(pew0, pew1))
           and abs(pew0[0]) > 0, '%s / %s' % (pew0, pew1))
        if export:                                   # een eigen export (blijft lokaal): totaal van de export = PEW
            import openpyxl
            ws = openpyxl.load_workbook(export, data_only=True).worksheets[0]
            data = [[('' if c is None else c) for c in rij[:21]] + [''] * (21 - len(rij[:21])) for rij in ws.iter_rows(values_only=True)]
            leeg = sh.getCellRangeByPosition(0, 0, 20, max(n, len(data)) + 5)
            leeg.clearContents(1023)
            sh.getCellRangeByPosition(0, 0, 20, len(data) - 1).setDataArray(tuple(tuple(r) for r in data))
            m2 = lo.macro(doc, 'ExportNormaliserenTest', ('FO - huidig',))
            doc.calculateAll()
            ok('eigen export: omgezet', bool(m2) and sh.getCellByPosition(0, 14).getString().startswith('Business'), m2 or '')
            print('        periode %s · regel 17: %s' % (sh.getCellByPosition(4, 3).getString(),
                  [sh.getCellByPosition(c, 16).getString() for c in (1, 10, 12, 14)]))
            print('        2. Ontw PEW huidig: kosten %.0f · opbrengsten %.0f · resultaat %.0f' % tuple(
                pew.getCellByPosition(6, r).getValue() for r in (19, 26, 28)))
    finally:
        doc.close(True)


def t_pptx():
    from pptx import Presentation
    namen = set()

    def alle(shapes):
        for sh in shapes:
            namen.add(sh.name)
            if sh.shape_type == 6:                  # groep
                alle(sh.shapes)
    pres = Presentation(PPTX)
    for slide in pres.slides:
        alle(slide.shapes)
    for indeling in pres.slide_layouts:            # de macro zoekt ook in de dia-indelingen (voettekst)
        alle(indeling.shapes)
    vba = open(os.path.join(ROOT, 'vba', 'CashflowNaarPowerPoint.bas'), encoding='cp1252').read()
    fow = open(os.path.join(ROOT, 'vba', 'FOWerkbestand.bas'), encoding='cp1252').read()
    npp = vba[vba.index('Public Sub NaarPowerPoint()'):]
    npp = npp[:npp.index('\nEnd Sub')]
    vgv = vba[vba.index('Private Sub VulGrafiekVorm('):]
    vgv = vgv[:vgv.index('\nEnd Sub')]
    import glob
    lint = {os.path.basename(p_): vba_lint(open(p_, encoding='cp1252').read())
            for p_ in sorted(glob.glob(os.path.join(ROOT, 'vba', '*.bas')) + glob.glob(os.path.join(ROOT, 'vba', '*.cls')))}
    ok('VBA: geen toewijzing aan een andere functie, elke Sub/Function netjes afgesloten (controle die LibreOffice mist)',
       not any(lint.values()), '; '.join('%s %s' % (k, v[:3]) for k, v in lint.items() if v) or '%d modules' % len(lint))
    zv = vba[vba.index('Private Function ZoekVorm('):]
    zv = zv[:zv.index('\nEnd Function')]
    ok('Naar PowerPoint: vormen rechtstreeks op naam, reeksbereik in één keer met terugval, tijd per grafiek',
       's.Shapes(naam)' in zv and 'shp.Name = naam' not in zv and 'ZetReeksFormule(reeks, fReeks, kol, n) Then ZetBereik' in vgv
       and 'NoteerGrafiekTijd vorm, tGraf' in vgv and 'Per grafiek (s)' in vba)
    ok('Naar PowerPoint sneller: tijden in de eindmelding, PowerPoint geminimaliseerd, vormlijst, eerst (uit) weg',
       'TijdOverzicht()' in npp and 'WindowState = 2' in npp and 'BouwVormIndex pres' in npp
       and 'ScreenUpdating = False' in npp and vgv.index('VerwijderUitgezetteReeksen ch') < vgv.index('ZetBereik reeks')
       and 'ClearContents' not in vgv and 'Application.CalculateFull\n    CashflowNaarPowerPoint' not in fow
       and 'CashflowNaarPowerPoint.RekenTijd' in fow)
    nodig = set()
    for f in ('Grafieken', 'Tabellen'):
        body = vba[vba.index('Private Function %s()' % f):]
        body = body[:body.index('End Function')]
        nodig |= set(re.findall(r'Array\("([A-Z0-9_]+)"', body))
    nodig.discard('VT_TABEL')                       # sinds v20 niet meer in het sjabloon (de macro slaat hem over)
    import openpyxl
    pp = openpyxl.load_workbook(SJABLOON, read_only=True)['PowerPoint']
    for row in pp.iter_rows(min_row=8, max_row=320, min_col=3, max_col=6, values_only=True):
        if row[0] and isinstance(row[3], str) and re.fullmatch(r'[A-Z0-9_]+', row[3].strip()):
            nodig.add(row[3].strip())
    mist = sorted(nodig - namen)
    ok('PowerPoint-sjabloon: alle vormen die de macro vult zijn er', not mist, '%d vormen' % len(nodig) +
       (', mist: %s' % ', '.join(mist[:8]) if mist else ''))
    # v22: tabellen, palet en lettergrootte
    ok('PowerPoint-sjabloon: SC_TABEL is een tabel; de dia Update PEW heeft het vak PEW_BEELD (geen tabel, geen top 3)',
       any(sh.name == 'SC_TABEL' and sh.has_table for sl in pres.slides for sh in sl.shapes) and 'PEW_BEELD' in namen
       and 'PEW_TOP3' not in namen and 'PEW_TABEL' not in namen)
    rood = [sh.name for sl in pres.slides for sh in sl.shapes if sh.has_chart and sh.name in ('VP1_GRAFIEK', 'VP2_GRAFIEK')
            and sh.chart._chartSpace.xpath('.//c:ser[contains(string(c:tx), "umulatief %")]//a:srgbClr[@val="A16207"]')]
    ok('verkoop en transport: percentages bij de cumulatieve lijn donkergeel op beide grafieken', len(rood) == 2, ', '.join(rood))
    import pptx_v22 as PV
    kl = {}
    for sl in pres.slides:
        for sh in sl.shapes:
            if sh.has_chart:
                for ser in sh.chart._chartSpace.iter(PV.C + 'ser'):
                    sp = ser.find(PV.C + 'spPr')
                    c = sp.find('.//' + PV.A + 'srgbClr') if sp is not None else None
                    kl.setdefault((sh.name, PV._naam(ser).lower()), c.get('val') if c is not None else None)
    vorig = {k: v for k, v in kl.items() if k[1] == 'vorige prognose'}
    scen = {k: v for k, v in kl.items() if k[1] == 'scenario'}
    vp = [kl.get(('VP1_GRAFIEK', n)) for n in ('rijwoning', 'tweekapper', 'vrijstaand', 'appartement')]
    op = []
    for sl in pres.slides:
        for sh in sl.shapes:
            if sh.has_chart and sh.name in ('VP1_GRAFIEK', 'VP2_GRAFIEK'):
                cs_ = sh.chart._chartSpace
                ser = {PV._naam(x_): x_ for x_ in cs_.iter(PV.C + 'ser')}
                o, lb = ser.get('Opsomming'), ser.get('Cumulatief % (label)')
                mk = [x_ for x_ in cs_.iter(PV.C + 'ser') if PV._marker_reeks(x_)]
                if (o is not None and o.find('.//' + PV.C + 'dLblPos').get('val') == 't' and lb is not None
                        and lb.find('.//' + PV.C + 'dLblPos').get('val') == 'ctr' and mk
                        and mk[0].find(PV.C + 'marker/' + PV.C + 'symbol').get('val') == 'none'):
                    op.append(sh.name)
    ok('verkoop en transport (dia): opsomming boven de staaf, percentages in een rij bovenin, geen bolletje op de markering',
       len(op) == 2, ', '.join(op))
    ok('kleuren: vorige prognose geel, scenario rood, eigen kleuren per woningtype (dia)',
       vorig and set(vorig.values()) == {PV.VORIG_KL} and scen and set(scen.values()) == {PV.SCEN_KL} and vp == PV.TYPEN[:4],
       'vorige %s, scenario %s, types %s' % (sorted(set(vorig.values())), sorted(set(scen.values())), vp))
    import pptx_v22
    oud_palet, klein = set(), []
    for i, sl in enumerate(pres.slides, 1):
        for sh in sl.shapes:
            delen = [sh._element] + ([sh.chart._chartSpace] if sh.has_chart else [])
            for d in delen:
                oud_palet |= {c.get('val').upper() for c in d.iter(pptx_v22.A + 'srgbClr')} & set(pptx_v22.PALET)
                if sh.name.startswith('Slide Number') or sh.name == 'BT_GRAFIEK':
                    continue
                for tag in ('rPr', 'defRPr', 'endParaRPr'):
                    klein += ['dia %d %s %s' % (i, sh.name, r.get('sz')) for r in d.iter(pptx_v22.A + tag)
                              if r.get('sz') and int(r.get('sz')) < pptx_v22.MIN_SZ]
    ok('PowerPoint-sjabloon: alleen kleuren uit het werkboekpalet', not oud_palet, ', '.join(sorted(oud_palet)))
    ok('PowerPoint-sjabloon: geen tekst onder 8 pt', not klein, ', '.join(klein[:5]))
    vervallen = sorted(n for n in namen if n.startswith(('VR_', 'VO_')))
    ok('PowerPoint-sjabloon: 9 dia\'s, zonder vorige-huidig-realisatie en van verkoop naar omzet', len(pres.slides) == 9
       and not vervallen, ', '.join(vervallen[:5]))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--geen-bouw', action='store_true')
    ap.add_argument('--fo', help='een eigen oud FO om ook te testen (blijft lokaal)')
    ap.add_argument('--export', help='een eigen SAP-export voor FO - huidig om te testen (blijft lokaal)')
    ap.add_argument('--alleen-export', action='store_true', help='alleen de exporttest (snel)')
    a = ap.parse_args()
    if not a.geen_bouw:
        print('== Bouwen')
        code, uit = run([sys.executable, 'tools/bouw.py'])
        ok('bouwen', code == 0, uit.strip().splitlines()[-1] if uit.strip() else '')
        if code:
            print(uit[-2000:])
            return 1
    if a.alleen_export:
        lo = LO()
        try:
            t_export(lo, a.export)
        finally:
            lo.stop()
        return 1 if [n for n, g, _ in uitslag if not g] else 0
    print('== 1-2 Controles en kringen')
    t_controleer(DEMO_WB, None, 'demo', 4, toegestaan=('Aansluiting prijslijst',))   # de demo heeft SKO ≠ prijslijst (Corr)
    t_kringen()
    print('== 6 PowerPoint-sjabloon')
    t_pptx()
    t_palet_werkbestand()
    t_as_en_reserve()
    t_gedeelde_formules()
    t_zonder_prijslijst()
    t_sko_invoer()
    t_planning()
    t_naar_rato()
    t_per_bouwnummer()
    t_dump_sko()
    t_start_driehoekjes()
    t_bt_raster()
    t_vba_namen()
    t_daeb_dia2()
    t_dianummers()
    t_dia3_realisatie()
    t_weinig_tekst()
    t_bereik_en_totaal()
    print('== 3-5 Met LibreOffice: macro\'s en scenario\'s')
    lo = LO()
    try:
        t_export(lo, a.export)
        kopie = os.path.join(lo.tmp, 'demo.xlsm')
        controleer.testkopie(DEMO_WB, kopie)
        demo = lo.open(kopie)
        jaren_als_getal(demo)
        demo.calculateAll()
        vba_doc = t_vba(lo, S.DEMO, 'demo', python_doc=demo)
        bs_ = vba_doc.Sheets.getByName('Behind the scens')
        h_tekst = [bs_.getCellByPosition(7, r).getType().value for r in range(1, 14) if bs_.getCellByPosition(7, r).getString().strip().isdigit()]
        ok('Oud FO inlezen (VBA): periodes in Behind the scens kolom H blijven tekst (de SAP-export heeft tekst)',
           h_tekst and all(t == 'TEXT' for t in h_tekst), str(h_tekst[:4]))
        fa_ = vba_doc.Sheets.getByName('FO - actuals')
        fout_r = [r for r in range(1, 400) if fa_.getCellByPosition(17, r).getError() != 0]
        ok('FO - actuals: kwartaal (R) zonder fouten na Oud FO inlezen (VBA)', not fout_r, str(fout_r[:5]))
        tc = [bs_.getCellByPosition(0, r).getString() for r in range(120) if bs_.getCellByPosition(0, r).getType().value == 'TEXT'
              and bs_.getCellByPosition(0, r).getString().strip().isdigit()]
        ok('Oud FO inlezen (VBA): CODA-posten in Behind the scens als getal', not tc, str(tc[:5]))
        st_v = vba_doc.Sheets.getByName('Start')
        n_voor = st_v.DrawPage.getCount()
        try:
            vba_doc.getScriptProvider().getScript('vnd.sun.star.script:VBAProject.FOWerkbestand.StartKnoppen?language=Basic&location=document').invoke((), (), ())
        except Exception:
            pass
        namen = sorted(st_v.DrawPage.getByIndex(i).Name for i in range(st_v.DrawPage.getCount()))
        ok('Start: 13 knoppen staan vast in het bestand (ook zonder macro\'s); StartKnoppen maakt geen dubbele',
           n_voor >= 13 and st_v.DrawPage.getCount() == n_voor and 'btnOudFO' in namen and 'btnOvernemen' in namen
           and not tekst(st_v, 'J6'), '%d -> %d vormen: %s' % (n_voor, st_v.DrawPage.getCount(), namen[:6]))
        t_daeb100(demo, vba_doc)
        ok('standaard demo (VBA): Start D6 blijft standaard', tekst(vba_doc.Sheets.getByName('Start'), 'D6') == 'standaard',
           tekst(vba_doc.Sheets.getByName('Start'), 'D6'))
        t_nieuw_kwartaal(lo, vba_doc)
        try:                                       # de PowerPoint-module moet compileren (de knop zelf vraagt PowerPoint)
            sp = vba_doc.getScriptProvider()
            sp.getScript('vnd.sun.star.script:VBAProject.CashflowNaarPowerPoint.KnoppenControleren'
                         '?language=Basic&location=document').invoke((), (), ())
            ok('PowerPoint-module compileert en de knoppen worden gezet', True)
        except Exception as e:
            ok('PowerPoint-module compileert en de knoppen worden gezet', False, str(e)[:200])
        vba_doc.close(True)
        t_fo_overnemen(lo, demo)
        t_overzetten(lo, demo)
        t_sko_prijslijst(demo)
        t_sko_aantal_leeg(lo)
        t_daeb_pct(lo)
        t_prognose(demo)
        t_pew_leidend(demo)
        t_zonnepanelen(demo)
        t_overnemen_zonnepanelen(lo)
        t_scenarios(demo)
        t_daeb100_inlezen(lo)
        t_termijnen_schema(lo)
        demo.close(True)
        if a.fo:
            eigen = os.path.join(lo.tmp, 'eigen.xlsm')
            code, uit = run([sys.executable, 'tools/bouw.py', '--oud', a.fo, '--project', 'Test', '--out', eigen])
            ok('eigen FO: omzetten (Python)', code == 0)
            if code == 0:
                t_controleer(eigen, a.fo, 'eigen FO', 0, streng=False)
            d = t_vba(lo, os.path.abspath(a.fo), 'eigen FO')
            d.close(True)
    finally:
        lo.stop()
    fout = [n for n, g, _ in uitslag if not g]
    print('\n%d tests, %d fout' % (len(uitslag), len(fout)))
    for n in fout:
        print('  FOUT: ' + n)
    return 1 if fout else 0


if __name__ == '__main__':
    sys.exit(main())

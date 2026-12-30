#!/usr/bin/env python3
"""Records Maitres de Lorient Natation : lit Extranat (FFN) et refait le PDF et les images du site.

Regles : age = annee de la competition - annee de naissance ; nageur licencie au club au moment
de la perf ; departs de relais comptes ; seules les competitions publiees sur Extranat comptent.
Usage : python maj.py            (met tout a jour)
        python maj.py --dessin   (refait seulement PDF, images et historique)

Fichiers : donnees.json (tout ce que le robot sait), journal.csv (chaque changement, jamais efface),
historique.csv (chaque record battu depuis la creation du club), exclusions.csv (perfs a ignorer),
HISTORIQUE-MAITRES.xlsx (le tout pour Excel), PAUSE (s'il existe, le robot ne change plus rien).
"""
import csv, datetime, hashlib, html, json, math, pathlib, re, subprocess, sys, time, unicodedata, urllib.request
from zoneinfo import ZoneInfo

CLUB, NOM_CLUB = '2323', 'LORIENT NATATION'
BASE = 'https://ffn.extranat.fr/webffn/'
ICI = pathlib.Path(__file__).resolve().parent
DATA = ICI / 'donnees.json'
AUJ = datetime.datetime.now(ZoneInfo('Europe/Paris')).date()
NAGES = {'NL': 'Nage Libre', 'Dos': 'Dos', 'Bra.': 'Brasse', 'Pap.': 'Papillon', '4 N.': '4 Nages'}
EPREUVES = [f'{d} {n}' for n, ds in [('Nage Libre', (50, 100, 200, 400, 800, 1500)), ('Dos', (50, 100, 200)),
            ('Brasse', (50, 100, 200)), ('Papillon', (50, 100, 200)), ('4 Nages', (100, 200, 400))] for d in ds]
MOIS = dict(janvier=1, février=2, mars=3, avril=4, mai=5, juin=6, juillet=7, août=8, septembre=9, octobre=10,
            novembre=11, décembre=12)


def lire(url):
    for essai in range(4):
        try:
            req = urllib.request.Request(BASE + url, headers={'User-Agent': 'records-maitres-lorient-natation'})
            with urllib.request.urlopen(req, timeout=90) as r:
                s = r.read().decode('utf-8', 'replace')
            if 'Natation' not in s:
                raise RuntimeError('page inattendue')
            time.sleep(.4)
            return re.sub(r"data-tippy-content=('[^']*'|\"[^\"]*\")", '', s)
        except Exception as e:
            err = e
            time.sleep(5 * (essai + 1))
    raise RuntimeError(f'Extranat ne repond pas : {url} ({err})')


def txt(s):
    return re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', s))).strip()


def centi(t):
    m = re.fullmatch(r'(?:(\d+):)?(\d+):(\d\d)\.(\d\d)', t)
    return ((int(m[1] or 0) * 60 + int(m[2])) * 6000 + int(m[3]) * 100 + int(m[4])) if m else None


def date_fin(s):
    m = re.search(r'\(\w+\) (?:Le|Du) .*?(\d+)(?: ?er)? (\w+) (20\d\d)', txt(s))
    dates = re.findall(r'(\d+)(?: ?er)? ([a-zéû]+) (20\d\d)', txt(s).lower())
    d = [datetime.date(int(a), MOIS[mo], int(j)) for j, mo, a in dates if mo in MOIS]
    return d[0] if m and d else None


def nageurs_de(s):
    """Nageurs du club (tous ages) presents sur la page resultats d'une competition."""
    out = {}
    for tr in re.findall(r'(?s)<tr\b.*?</tr>', s):
        if 'idepr=' in tr:
            continue
        t = txt(tr)
        m, i = re.search(r'([^\[\]]+?) \((\d{4})/\d+ ans?\)', t), re.search(r'\[(\d+)\]', t)
        if m and i and ('fa-venus' in tr or 'fa-mars' in tr):
            out[i[1]] = dict(nom=m[1].strip(' *'), nais=int(m[2]), sx='F' if 'fa-venus' in tr else 'M')
    return out


def fiche(iuf, nais):
    """Perfs Maitres d'un nageur nagees avec une licence du club."""
    out = []
    for bassin in ('25', '50'):
        s = lire(f'nat_recherche.php?idact=nat&idrch_id={iuf}&idopt=prf&idbas={bassin}')
        if f'[{iuf}]' not in txt(s):
            raise RuntimeError(f'fiche {iuf} illisible')
        pool = None
        for m in re.finditer(r'(?s)Bassin : (\d+) m|<tr\b.*?</tr>', s):
            if m[1]:
                pool = m[1]
                continue
            c = [txt(x) for x in re.findall(r'(?s)<t[dh]\b[^>]*>(.*?)</t[dh]>', m[0])]
            b = re.search(r'Bassin : (\d+)', txt(m[0]))
            if b:
                pool = b[1]
                continue
            if len(c) < 9 or c[8] != NOM_CLUB or pool != bassin:
                continue
            e, t = re.fullmatch(r'(\d+) (.+)', c[0]), centi(c[1])
            d = re.fullmatch(r'(\d\d)/(\d\d)/(\d{4})', c[5])
            if not (e and t and d and e[2] in NAGES) or int(d[3]) - nais < 25:
                continue
            ci = re.search(r'idcpt=(\d+)', m[0])
            out.append([pool, f'{e[1]} {NAGES[e[2]]}', t, f'{d[3]}-{d[2]}-{d[1]}',
                        re.sub(r' \([A-Z]{3}\).*', '', c[4]), ci[1] if ci else ''])
    return out


def exclusions():
    f = ICI / 'exclusions.csv'
    if not f.exists():
        return set()
    with open(f, encoding='utf-8-sig', newline='') as h:
        return {(r['numero_ffn'].strip(), r['bassin'].strip(), r['epreuve'].strip(), r['temps'].strip().replace('.', ','),
                 r['date'].strip()) for r in csv.DictReader(h, delimiter=';') if r['numero_ffn'].strip()}


def fr(d):
    return f'{d[8:10]}/{d[5:7]}/{d[:4]}'


def perfs(data):
    """Toutes les perfs retenues : (case du tableau, temps, nom, date, lieu, competition, numero FFN)."""
    non = exclusions()
    for iuf, n in data['nageurs'].items():
        for pool, ep, t, d, lieu, cid in n['perfs']:
            if (iuf, pool, ep, temps(t), fr(d)) not in non:
                yield (n['sx'], pool, ep, (int(d[:4]) - n['nais'] - 20) // 5), t, n['nom'], d, lieu, cid, iuf


def historique(data):
    """Chaque record battu depuis la creation du club, dans l'ordre des dates."""
    H, best = [], {}
    for k, t, nom, d, lieu, cid, iuf in sorted(perfs(data), key=lambda x: (x[3], x[1])):
        a = best.get(k)
        if a is None or t < a[0]:
            H.append((k, t, nom, d, lieu, cid, a))
            best[k] = (t, nom, d)
    return H


COL_H = ['date_perf', 'sexe', 'bassin', 'categorie', 'epreuve', 'nageur', 'temps', 'secondes', 'lieu', 'ancien_temps',
         'ancien_detenteur', 'ancienne_date', 'gain_secondes', 'competition']
COL_J = ['date_robot', 'evenement'] + COL_H


def ligne(k, t, nom, d, lieu, cid, a):
    return [fr(d), 'Dames' if k[0] == 'F' else 'Messieurs', k[1], f'C{k[3]}', k[2], nom, temps(t), f'{t / 100:.2f}'.replace('.', ','),
            lieu, temps(a[0]) if a else '', a[1] if a else '', fr(a[2]) if a else '',
            f'{(a[0] - t) / 100:.2f}'.replace('.', ',') if a else '',
            f'{BASE}resultats.php?idact=nat&idcpt={cid}&go=res&idclb={CLUB}' if cid else '']


def ecrire_csv(nom, colonnes, lignes, ajout=False):
    f = ICI / nom
    neuf = not (ajout and f.exists())
    with open(f, 'w' if neuf else 'a', encoding='utf-8-sig' if neuf else 'utf-8', newline='') as h:
        w = csv.writer(h, delimiter=';')
        if neuf:
            w.writerow(colonnes)
        w.writerows(lignes)


def journal(evenements):
    """Ajoute des lignes au journal ; il n'est jamais reecrit."""
    h = datetime.datetime.now(ZoneInfo('Europe/Paris')).strftime('%d/%m/%Y %H:%M')
    ecrire_csv('journal.csv', COL_J, [[h] + e for e in evenements], ajout=True)


def classeur(data):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    with open(ICI / 'journal.csv', encoding='utf-8-sig', newline='') as h:
        J = list(csv.reader(h, delimiter=';'))[1:]
    H = historique(data)
    R = records(data)
    ordre = lambda k: (k[0], k[1], EPREUVES.index(k[2]), k[3])
    onglets = [('Records actuels', COL_H[:9] + COL_H[13:], [(lambda l: l[:9] + l[13:])(ligne(k, *R[k], None)) for k in sorted(R, key=ordre)]),
               ('Historique depuis 2010', COL_H, [ligne(*x) for x in reversed(H)]),
               ('Journal du robot', COL_J, J[::-1]),
               ('Toutes les perfs', COL_H[:9] + COL_H[13:],
                [(lambda l: l[:9] + l[13:])(ligne(k, t, n, d, li, c, None)) for k, t, n, d, li, c, _ in
                 sorted(perfs(data), key=lambda x: x[3], reverse=True)])]
    wb = Workbook()
    wb.remove(wb.active)
    larg = dict(nageur=27, ancien_detenteur=27, lieu=24, competition=60, epreuve=16, evenement=20, date_robot=17)
    for nom, cols, lignes in onglets:
        ws = wb.create_sheet(nom)
        ws.append([c.replace('_', ' ').capitalize() for c in cols])
        for l in lignes:
            v = []
            for c, x in zip(cols, l):
                if x and c in ('secondes', 'gain_secondes'):
                    x = float(x.replace(',', '.'))
                elif x and c == 'bassin':
                    x = int(x)
                elif x and c in ('date_perf', 'ancienne_date'):
                    x = datetime.datetime.strptime(x, '%d/%m/%Y')
                v.append(x)
            ws.append(v)
        for i, c in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = larg.get(c, 13)
            if c in ('date_perf', 'ancienne_date'):
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, i).number_format = 'DD/MM/YYYY'
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='5B2EA6')
        ws.freeze_panes, ws.auto_filter.ref = 'A2', ws.dimensions
    wb.save(ICI / 'HISTORIQUE-MAITRES.xlsx')


def records(data):
    R = {}
    for k, t, nom, d, lieu, cid, _ in perfs(data):
        if k not in R or (t, d) < (R[k][0], R[k][2]):
            R[k] = (t, nom, d, lieu, cid)
    return R


def temps(t):
    return f'{t // 6000:02d}:{t // 100 % 60:02d},{t % 100:02d}'


def enregistrer(data):
    DATA.write_text(json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('},"', '},\n"'), 'utf-8')


def maj():
    data = json.loads(DATA.read_text('utf-8'))
    # records publies la derniere fois (avant d'eventuelles nouvelles exclusions)
    avant = {tuple(k): tuple(v) for k, v in data['publies']} if 'publies' in data else records(data)
    lues = set(data['competitions_lues'])
    liste = []
    for an in (AUJ.year - 1, AUJ.year, AUJ.year + 1):
        liste += re.findall(r'idcpt=(\d+)', lire(f'competitions.php?idact=nat&idrch=str%7C{CLUB}&idann={an}'))
    liste = list(dict.fromkeys(liste))
    if len(liste) < 10:
        raise RuntimeError("liste des competitions vide : Extranat a peut-etre change, rien n'est modifie")
    nouvelles = [c for c in liste if c not in lues]
    print(len(liste), 'competitions recentes,', len(nouvelles), 'a lire')
    for c in nouvelles:
        s = lire(f'resultats.php?idact=nat&idcpt={c}&go=res&idclb={CLUB}')
        for iuf, n in nageurs_de(s).items():
            if AUJ.year - n['nais'] >= 24 and iuf not in data['nageurs']:
                data['nageurs'][iuf] = dict(n, perfs=[])
                print('  nouveau Maitre :', n['nom'])
        fin = date_fin(s)
        if fin and (AUJ - fin).days > 14:      # avant, les resultats peuvent encore etre completes
            lues.add(c)
    soucis = 0
    for iuf, n in data['nageurs'].items():
        try:
            p = fiche(iuf, n['nais'])
        except RuntimeError as e:
            soucis += 1
            print('  !', n['nom'], e)
            if soucis > 10:
                raise RuntimeError("trop de fiches illisibles, rien n'est modifie")
            continue
        if len(p) < .8 * len(n['perfs']) - 1:   # fiche tronquee : on garde ce qu'on avait
            print('  ! fiche incomplete ignoree :', n['nom'], len(p), '<', len(n['perfs']))
            continue
        n['perfs'] = sorted(p, key=lambda x: (x[3], x[0], x[1], x[2]))
    data['competitions_lues'] = sorted(lues, key=int)
    apres = records(data)
    if len(apres) < len(avant) - 5:
        raise RuntimeError(f"{len(avant)} records avant, {len(apres)} apres : anormal, rien n'est modifie")
    neuf = [(k, v) for k, v in apres.items() if k not in avant or v[0] < avant[k][0]]
    enregistrer(data)
    lignes = [f'{len(neuf)} nouveau(x) record(s) Maitres']
    for (sx, pool, ep, c), v in sorted(neuf):
        a = avant.get((sx, pool, ep, c))
        lignes.append(f"- {v[1]} : {ep} {pool} m, C{c} {'dames' if sx == 'F' else 'messieurs'}, {temps(v[0])}"
                      + (f' (avant : {temps(a[0])}, {a[1]})' if a else ' (premier temps)'))
    (ICI / 'dernieres-nouveautes.txt').write_text('\n'.join(lignes) + '\n', 'utf-8')
    print('\n'.join(lignes))
    ev = [['record battu' if k in avant else 'premier temps'] + ligne(k, *v, avant.get(k)) for k, v in sorted(neuf)]
    for k, a in sorted(avant.items()):         # record retire ou corrige par la FFN, ou perf exclue
        v = apres.get(k)
        if v is None or v[0] > a[0]:
            ev.append(['record retire'] + ligne(k, *(v or a), a if v else None))
    if ev:
        journal(ev)
    return data


# ---------------------------------------------------------------- dessin
def police(*noms):
    for n in noms:
        for d in ('/usr/share/fonts/truetype/crosextra/', 'C:/Windows/Fonts/'):
            if pathlib.Path(d + n).exists():
                return d + n
    raise RuntimeError('police introuvable : ' + ', '.join(noms))


def signature(data):
    return hashlib.sha1(repr((AUJ.year, sorted(records(data).items()))).encode()).hexdigest()


def polices():
    return police('Carlito-Bold.ttf', 'calibrib.ttf'), police('Carlito-Regular.ttf', 'calibri.ttf')


def dessin(data):
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
    gras, maigre = polices()
    for n, f in (('B', gras), ('R', maigre), ('T', str(ICI / 'titre.ttf'))):
        pdfmetrics.registerFont(TTFont(n, f))
    sw = pdfmetrics.stringWidth
    maj_ = lambda s: unicodedata.normalize('NFD', s.upper()).encode('ascii', 'ignore').decode()
    R = records(data)
    W, H = 841.92, 595.32
    X = 16
    TW = W - 2 * X
    c = canvas.Canvas(str(ICI / 'RECORDS-MAITRES.pdf'), pagesize=(W, H))
    c.setTitle('Records Maîtres - Lorient Natation')
    c.setAuthor('Lorient Natation')
    pages = (('F', '25', '25m-dames'), ('F', '50', '50m-dames'), ('M', '25', '25m-messieurs'), ('M', '50', '50m-messieurs'))
    for sx, pool, _ in pages:
        ev = [e for e in EPREUVES if not (pool == '50' and e == '100 4 Nages')]
        cm = max(max((k[3] for k in R if k[0] == sx and k[1] == pool), default=5), 5)
        top, th, hh, lw, bot = H - 16, 42, 19, 60, 26
        cw, rh = (TW - lw) / cm, (top - th - hh - bot) / len(ev)
        c.setFillColorRGB(0, .69, .314)
        c.rect(X, top - th, TW, th, fill=1, stroke=0)
        s, fs = f"RECORDS MAITRES {pool}M - {'DAMES' if sx == 'F' else 'MESSIEURS'}", 31
        c.saveState()
        c.setFillColorRGB(1, 1, 1)
        c.translate(W / 2 - sw(s, 'T', fs) / 2 - 4, top - th + 10)
        c.transform(1, 0, .22, 1, 0, 0)
        c.setFont('T', fs)
        c.drawString(0, 0, s)
        c.restoreState()
        y = top - th
        c.setFillColorRGB(.47, .76, 1)
        c.rect(X, y - hh, TW, hh, fill=1, stroke=0)
        c.setFillColorRGB(0, 0, 0)
        c.setFont('B', 9)
        c.drawCentredString(X + lw / 2, y - hh / 2 - 3, AUJ.strftime('%d/%m/%Y'))
        for i in range(1, cm + 1):
            cx = X + lw + cw * (i - .5)
            c.setFont('B', 10)
            c.drawCentredString(cx, y - 9.5, f'C{i}')
            c.setFont('R', 6.5)
            c.drawCentredString(cx, y - 16.8, f'{20 + 5 * i}-{24 + 5 * i} ans')
        y -= hh
        for j, e in enumerate(ev):
            yt = y - rh * j
            c.setFillColorRGB(0, 0, 0)
            c.setFont('R', 7.5)
            c.drawCentredString(X + lw / 2, yt - rh / 2 - 2.5, e)
            for i in range(1, cm + 1):
                p, x = R.get((sx, pool, e, i)), X + lw + cw * (i - 1)
                cx = x + cw / 2
                if not p:
                    c.setFillColorRGB(.6, .6, .6)
                    c.setFont('R', 6)
                    c.drawCentredString(cx, yt - rh / 2 - 2, 'A ETABLIR')
                    continue
                if p[2][:4] == str(AUJ.year):
                    c.setFillColorRGB(1, 1, 0)
                    c.rect(x, yt - rh, cw, rh, fill=1, stroke=0)
                c.setFillColorRGB(0, 0, 0)
                n, f = maj_(p[1]).replace('LORLEACH', "LORLEAC'H"), 6.6
                if sw(n, 'B', 5.2) > cw - 2:
                    n = n.rsplit(' ', 1)[0] + ' ' + n.rsplit(' ', 1)[1][0] + '.'
                while sw(n, 'B', f) > cw - 2:
                    f -= .1
                l = rh / 3
                c.setFont('B', f)
                c.drawCentredString(cx, yt - l + 1.9, n)
                c.setFont('R', 6.6)
                c.drawCentredString(cx, yt - 2 * l + 2.1, f'{p[2][5:7]}/{p[2][:4]}')
                c.setFont('R', 7.2)
                c.drawCentredString(cx, yt - 3 * l + 2.3, temps(p[0]))
        b = y - rh * len(ev)
        c.setLineWidth(.6)
        for j in range(len(ev) + 1):
            c.line(X, y - rh * j, X + TW, y - rh * j)
        for i in range(cm + 1):
            c.line(X + lw + cw * i, y + hh, X + lw + cw * i, b)
        c.line(X, y + hh, X + TW, y + hh)
        c.setLineWidth(1.5)
        c.rect(X, b, TW, top - b, fill=0)
        c.setFillColorRGB(0, 0, 0)
        c.setFont('R', 7)
        c.drawString(X, 13, 'Records établis à partir des résultats publiés sur Extranat (FFN).')
        c.drawRightString(X + TW, 13, f'En jaune : record {AUJ.year}')
        c.showPage()
    c.save()
    for i, (_, _, nom) in enumerate(pages, 1):
        subprocess.run(['pdftoppm', '-r', '200', '-png', '-singlefile', '-f', str(i), '-l', str(i),
                        str(ICI / 'RECORDS-MAITRES.pdf'), str(ICI / nom)], check=True)
    banniere(R, gras, maigre)


def banniere(R, gras, maigre):
    from PIL import Image, ImageDraw, ImageFont
    W, H = 1600, 340
    im = Image.new('RGB', (W, H))
    d = ImageDraw.Draw(im)
    for x in range(W):
        k = x / W
        d.line([(x, 0), (x, H)], fill=tuple(round(a + (b - a) * k) for a, b in zip((42, 18, 87), (91, 46, 166))))
    for i in range(5):
        pts = [(x, 250 + i * 19 + 5 * math.sin(x / 45 + i)) for x in range(0, W + 8, 8)]
        d.line(pts, fill=(104, 70, 170), width=1)
    o, f = (255, 210, 63), (214, 160, 20)
    d.arc([94, 78, 160, 146], 60, 300, fill=o, width=13)
    d.arc([242, 78, 308, 146], 240, 120, fill=o, width=13)
    d.polygon([(138, 72), (264, 72), (250, 140), (222, 174), (180, 174), (152, 140)], fill=o)
    d.rectangle([191, 174, 211, 214], fill=f)
    d.rounded_rectangle([148, 212, 254, 240], 8, fill=o)
    d.polygon([(201 + (32 if i % 2 == 0 else 13) * math.sin(i * math.pi / 5),
                122 - (32 if i % 2 == 0 else 13) * math.cos(i * math.pi / 5)) for i in range(10)], fill=(255, 241, 176))
    p = lambda g, t: ImageFont.truetype(gras if g else maigre, t)
    d.text((344, 62), 'RECORDS MAÎTRES', font=p(1, 108), fill='white')
    d.text((346, 172), f"Lorient Natation  ·  mis à jour le {AUJ.strftime('%d/%m/%Y')}", font=p(0, 44), fill=(214, 200, 245))
    x = 346
    for n, t in ((len(R), 'records établis'), (sum(v[2][:4] == str(AUJ.year) for v in R.values()), f'battus en {AUJ.year}')):
        w = d.textlength(t, font=p(0, 32)) + 56
        d.rounded_rectangle([x, 230, x + w, 328], 18, fill='white')
        d.text((x + 28, 232), str(n), font=p(1, 56), fill=(91, 46, 166))
        d.text((x + 28, 284), t, font=p(0, 32), fill=(42, 18, 87))
        x += w + 22
    im.save(ICI / 'banniere.png')


def tout_refaire(data):
    dessin(data)
    ecrire_csv('historique.csv', COL_H, [ligne(*x) for x in historique(data)])
    classeur(data)
    data['dessin'] = signature(data)
    data['publies'] = sorted([list(k), list(v)] for k, v in records(data).items())
    enregistrer(data)
    print('tableaux, PDF et historique refaits')


if __name__ == '__main__':
    if '--dessin' in sys.argv:
        if '--retour' in sys.argv:
            quand = sys.argv[sys.argv.index('--retour') + 1]
            journal([[f'retour au {quand}'] + [''] * len(COL_H)])
            (ICI / 'dernieres-nouveautes.txt').write_text(f'retour en arriere au {quand}, robot en pause\n', 'utf-8')
        tout_refaire(json.loads(DATA.read_text('utf-8')))
    elif (ICI / 'PAUSE').exists():
        print('Robot en pause (fichier PAUSE) : rien n est modifie')
    else:
        donnees = maj()
        if donnees.get('dessin') != signature(donnees) or not (ICI / 'HISTORIQUE-MAITRES.xlsx').exists():
            tout_refaire(donnees)                # un record a change (ou nouvelle annee)
        else:                                    # rien de neuf : seule la date de la banniere change
            banniere(records(donnees), *polices())
            print('aucun changement, banniere datee du jour')

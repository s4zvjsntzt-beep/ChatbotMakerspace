"""Vergleicht die Excel-Formeln mit einer unabhängigen Referenzrechnung.  Aufruf: python3 test_rechner.py [Anzahl]"""
import datetime as dt, random, sys, tempfile
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import build as B

D = dt.date
P = {j: {p[0]: p[2 + j] for p in B.PARAM if len(p) > 1} for j in (0, 1)}
FL = {a[0]: a[2:5] for a in B.ARTEN}


def rnd(x, n=0):
    return float(Decimal(repr(round(x, 9))).quantize(Decimal(1).scaleb(-n), ROUND_HALF_UP))


def referenz(d):
    p = P[1 if d["monat"] >= D(2027, 1, 1) else 0]
    n = len(d["rolle"])
    g = lambda k, i: (d.get(k) or [None] * n)[i] or 0
    ja = lambda k, i: g(k, i) == "ja"
    m = d["monat"]
    alter = [m.year - b.year - ((m.month, m.day) < (b.month, b.day)) for b in d["geb"]]
    rolle = d["rolle"]
    elt = [i for i in range(n) if rolle[i] in ("Antragsteller/in", "Partner/in")]
    kinder = [i for i in range(n) if rolle[i] == "Kind" and alter[i] < 25]
    bg, mj = elt + kinder, [i for i in kinder if alter[i] < 18]
    paar = "Partner/in" in rolle
    ae = not paar and bool(mj)
    stufe = lambda i: p["p_RB2" if paar else "p_RB1"] if i in elt else p["p_RB3"] if alter[i] > 17 else p["p_RB4"] if alter[i] > 13 else p["p_RB5"] if alter[i] > 5 else p["p_RB6"]
    miete, heiz = d.get("miete", 0), d.get("heiz", 0)
    kdu = miete
    if d.get("ang_miete") and d.get("voll") != "ja":
        kdu = min(miete, d["ang_miete"] * (1.5 if d.get("karenz") == "ja" else 1))
    kopf = rnd((kdu + min(heiz, d.get("ang_heiz") or heiz)) / (n + d.get("weitere", 0)), 2)
    satz = 0
    if ae:
        satz = .12 * len(mj)
        if any(alter[i] < 7 for i in mj) or sum(alter[i] < 16 for i in mj) >= 2:
            satz = max(satz, .36)
        satz = min(.6, satz)
    ohne, bedarf, ea, so, absetz, eb, en, gafb = {}, {}, {}, {}, {}, {}, {}, {}
    grund = {i: min(g("rente_b", i), 281.5, 100 + .3 * max(0, g("rente_b", i) - 100)) if ja("w_gr", i) else 0 for i in range(n)}
    for i in bg:
        rb = stufe(i)
        mb = (.17 if ja("schwanger", i) else 0) + (.35 if ja("beh", i) else 0) + (satz if rolle[i] == "Antragsteller/in" else 0)
        ww = .023 if alter[i] > 17 else .014 if alter[i] > 13 else .012 if alter[i] > 5 else .008
        ohne[i] = rb + rnd(min(rb, rb * mb + g("ernaehrung", i)), 2) + g("haerte", i) + (rnd(rb * ww, 2) if d.get("wwdez") == "ja" else 0)
        bedarf[i] = ohne[i] + kopf
        eb[i] = g("lohn_b", i) + g("mini", i) + g("gew_b", i)
        en[i] = g("lohn_n", i) + g("mini", i) + g("gew_n", i)
        vers = (30 if alter[i] > 17 else 0) + g("a_kfz", i) + g("a_vers", i)
        azubi = ja("u25", i) and alter[i] < 25
        ga = p["p_Minijob"] if azubi else 100
        if eb[i] > 400:
            ga = max(ga, vers + g("a_wk", i))
        ga = min(ga, eb[i])
        frei = 0
        for von, bis, s in ((100, 520, 0 if azubi else .2), (520, 1000, .3), (1000, 1500 if mj else 1200, .1)):
            if eb[i] > von:
                frei += s * (min(eb[i], bis) - von)
        frei = rnd(frei, 2)
        gafb[i] = ga + frei
        rest = max(0, en[i] - ga - frei)
        ea[i] = max(0, rest - g("a_uh", i))
        s = sum(g(k, i) * FL[k][0] for k in FL)
        so[i] = max(0, s - grund[i] - max(0, g("a_uh", i) - rest))
        absetz[i] = 0 if eb[i] else vers
    kg = {i: 0 if ja("keinkg", i) else p["p_KG"] for i in kinder}
    ek = lambda i, extra: ea[i] + max(0, so[i] + extra - absetz[i])
    # UVG
    uB, uA = dict.fromkeys(range(n), 0), dict.fromkeys(range(n), 0)
    brutto = lambda i: eb[i] + sum(g(k, i) * FL[k][2] for k in FL)
    for i in mj:
        if ja("uvg", i) and d.get("verh") != "ja":
            u = p["p_MU_0" if alter[i] < 6 else "p_MU_6" if alter[i] < 12 else "p_MU_12"] - p["p_KG"] - g("uh_kind", i) - g("waise", i)
            if ja("keineschule", i):
                u -= .5 * max(0, en[i] - 202.5)
            u = round(u, 6)
            uB[i] = 0 if u < 5 else -int(-u // 1)
            if alter[i] < 12 or brutto(0) >= 600 or (uB[i] and ek(i, kg[i] + uB[i]) >= bedarf[i]):
                uA[i] = uB[i]
    # Wohngeld
    wm = [i for i in range(n) if not ja("keinwg", i)]
    summe, k = 0, len(wm)
    for i in wm:
        lohn = max(0, g("lohn_b", i) - max(102.5, g("w_wk", i))) if g("lohn_b", i) else 0
        roh = lohn + g("mini", i) + g("gew_b", i) + sum(g(a, i) * FL[a][1] for a in FL) - min(8.5, g("rente_b", i)) + uB[i]
        summe += roh * (1 - .1 * sum(ja(x, i) for x in ("w_st", "w_kv", "w_rv")))
        summe -= grund[i] + g("w_uh", i) + (150 if ja("w_beh", i) else 0)
        if i in kinder:
            summe -= min(100, eb[i])
        if i == 0 and ae and "Sonstige" not in rolle and not d.get("weitere"):
            summe -= 110
    wg = 0
    if k and d.get("mst") and miete:
        a, b, c, m0, y0 = B.ABC[k - 1]
        f, w, s = min(k, 5), max(0, k - 5), d["mst"] - 1
        hoechst = B.MIETE[f][s] + w * B.MIETE_W[s] + B.KLIMA[f - 1] + w * B.KLIMA_W
        M = max(m0, min(miete * k / (n + d.get("weitere", 0)), hoechst) + B.HEIZ[f - 1] + w * B.HEIZ_W)
        Y = max(y0, summe)
        wg = rnd(1.15 * (M - (a + b * M + c * Y) * Y))
        grenze = min(p["p_V_WGmax"], 60000 + 30000 * (k - 1))
        if wg < p["p_WG_Min"] or sum(g("verm", i) for i in wm) > grenze:
            wg = 0
    # Kinderzuschlag
    kk = [i for i in kinder if kg[i]]
    v = sum(g("verm", i) for i in bg)
    kiz = 0
    if kk and sum(brutto(i) for i in elt) >= (900 if paar else 600):
        em = 654 if paar else 445
        bed = sum(ohne[i] for i in elt) + rnd(kopf * len(bg) * em / (em + 132 * len(kk)), 2)
        sonst = sum(max(0, so[i] - absetz[i]) for i in elt)
        ges = sonst + sum(ea[i] for i in elt)
        voll = max(0, sonst - bed)
        kiz = sum(max(0, 297 - .45 * ek(i, uB[i])) for i in kk) - .45 * (max(0, ges - bed) - voll) - voll
        kiz = rnd(max(0, kiz - max(0, v - 40000 - 15000 * (len(bg) - 1))))

    def luecke(u):
        off = ueber = 0
        for i in kinder:
            e = ek(i, kg[i] + u[i])
            off += max(0, bedarf[i] - e); ueber += min(kg[i], max(0, e - bedarf[i]))
        return round(off + sum(bedarf[i] - ek(i, ueber if i == 0 else 0) for i in elt), 2)
    lA, lB = luecke(uA), luecke(uB)
    frei = sum(5000 if alter[i] < 30 else 10000 if alter[i] < 40 else 12500 if alter[i] < 50 else 20000 for i in bg)
    grundv = v <= frei and any(15 <= alter[i] < 67 and not ja("nichterw", i) for i in bg)
    sgb = max(0, lA) if grundv else 0
    if sgb:
        sgb += 25 * sum(ek(i, kg[i] + uA[i]) < bedarf[i] - 1e-9 for i in kinder)
    nach = max(0, lB - wg - kiz)
    weg = "B" if not grundv or nach <= 0 else "A"
    erw = nach > 0 and kiz > 0 and nach <= 100 and sum(gafb[i] for i in elt) >= 100
    sk = sum(kg.values())
    A = [sk, sum(uA.values()), 0, 0, sgb]
    Bw = [sk, sum(uB.values()), wg, kiz if nach <= 0 or erw or not grundv else 0, 0]
    return A, Bw, weg


def zufall(r):
    monat = r.choice([D(2026, 7, 1), D(2026, 12, 1), D(2027, 1, 1), D(2027, 2, 1)])
    paar, nk = r.random() < .4, r.choice([0, 1, 1, 2, 2, 3, 4, 5])
    rolle = ["Antragsteller/in"] + ["Partner/in"] * paar + ["Kind"] * nk + (["Sonstige"] if r.random() < .15 else [])
    n = len(rolle)
    tag = lambda a, b: monat - dt.timedelta(days=r.randint(a * 365 + 10, b * 365))
    geb = [tag(0, 26) if x == "Kind" else tag(19, 70) for x in rolle]
    vl = lambda q, fn: [fn(i) if r.random() < q else None for i in range(n)]
    j = lambda q: vl(q, lambda i: "ja")
    d = dict(monat=monat, rolle=rolle, geb=geb, miete=r.randint(300, 1500), heiz=r.randint(0, 250), mst=r.randint(1, 7))
    if r.random() < .8: d["ang_miete"] = r.randint(400, 1100)
    if r.random() < .3: d["ang_heiz"] = r.randint(50, 200)
    for k, q in (("karenz", .4), ("voll", .1), ("wwdez", .3), ("verh", .3)):
        if r.random() < q: d[k] = "ja"
    if r.random() < .1: d["weitere"] = 1
    for k, q in (("nichterw", .1), ("u25", .2), ("keinkg", .05), ("uvg", .6), ("keineschule", .15), ("keinwg", .04), ("schwanger", .05), ("beh", .1),
                 ("w_st", .4), ("w_kv", .5), ("w_rv", .5), ("w_beh", .1), ("w_gr", .1)):
        d[k] = j(q)
    lohn = [r.randint(150, 3200) if r.random() < (.12 if x == "Kind" else .6) else None for x in rolle]
    d["lohn_b"], d["lohn_n"] = lohn, [round(x * .76, 2) if x else None for x in lohn]
    for k, q, m in (("mini", .1, 600), ("gew_b", .08, 1500), ("a_wk", .3, 250), ("a_kfz", .2, 60), ("a_vers", .2, 40), ("a_uh", .05, 300), ("ernaehrung", .05, 80),
                    ("haerte", .05, 80), ("w_wk", .1, 300), ("w_uh", .05, 250), ("verm", .5, 30000 if r.random() < .8 else 150000)):
        d[k] = vl(q, lambda i: r.randint(5, m))
    d["gew_n"] = [round(x * .8, 2) if x else None for x in d["gew_b"]]
    for k, *_ in B.ARTEN:
        q = {"uh_kind": .1, "rente_b": .08}.get(k, .03)
        d[k] = [r.randint(50, 700) if (r.random() < q and (rolle[i] == "Kind" or k not in ("uh_kind", "waise"))) else None for i in range(n)]
    return d


if __name__ == "__main__":
    N = int(sys.argv[1]) if len(sys.argv) > 1 else 60
    r, tmp = random.Random(4711), Path(tempfile.mkdtemp())
    faelle = {f"f{i}": zufall(r) for i in range(N)}
    for n, d in faelle.items():
        B.baue(tmp / f"{n}.xlsx", daten=d, makros=False)
    erg = B.rechne([tmp / f"{n}.xlsx" for n in faelle])
    fehler, wege = 0, {"A": 0, "B": 0}
    for n, d in faelle.items():
        A, Bw, weg = referenz(d)
        x = lambda c: [float(erg[n].get(("Ergebnis", f"{c}{z}"), 0)) for z in range(7, 12)]
        ist, soll = x("C") + x("D") + x("E"), A + Bw + (A if weg == "A" else Bw)
        wege[weg] += 1
        kaputt = [k for k, v in erg[n].items() if isinstance(v, str) and v.startswith("#")]
        if kaputt or any(abs(a - b) > .011 for a, b in zip(ist, soll)):
            fehler += 1
            print(n, weg, "\n Excel ", [round(v, 2) for v in ist], "\n Soll  ", [round(v, 2) for v in soll], kaputt[:3])
    print(f"{N} Fälle, {fehler} Abweichungen, Wege {wege}")
    sys.exit(bool(fehler))

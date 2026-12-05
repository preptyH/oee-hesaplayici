"""OEE hesaplayici: python tests/oee_hesaplayici_test.py (file://, aga istek yok)."""
import math
import sys
from pathlib import Path
from playwright.sync_api import sync_playwright

URL = (Path(__file__).resolve().parent.parent / "index.html").as_uri()
hata = []


def k(ad, c, d=""):
    if not c:
        hata.append(ad)
    print(("OK   " if c else "HATA ") + ad, "" if c else d)


G = dict(planli=420, durus=55, cevrim=30, toplam=640, hatali=18, dkMaliyet=120, hurdaMaliyet=85, yilVardiya=250, hedef=85)
with sync_playwright() as p:
    b = p.chromium.launch(headless=True)
    pg = b.new_context(viewport={"width": 390, "height": 844}).new_page()
    kon, ag = [], []
    pg.on("console", lambda m: kon.append(m.text) if m.type == "error" else None)
    pg.on("pageerror", lambda e: kon.append(str(e)))
    pg.on("request", lambda r: ag.append(r.url) if not r.url.startswith("file:") else None)
    pg.goto(URL)
    r = pg.evaluate("g=>window.OEE.hesapla(g)", G)
    k("A=365/420", math.isclose(r["A"], 365 / 420))
    k("P=(30*640/60)/365", math.isclose(r["P"], 320 / 365))
    k("Q=622/640", math.isclose(r["Q"], 622 / 640))
    k("OEE = iyi adet*cevrim/planli (bagimsiz formul)", math.isclose(r["OEE"], 622 * 30 / 60 / 420), str(r["OEE"]))
    k("duruş maliyeti 6600", r["durusMaliyet"] == 6600)
    k("hurda 1530 (ayri kalem); toplam = zaman kaybi 13080 + hurda 1530 = 14610 (v1.1: tum kayip zamani fiyatli)", r["hurdaMaliyet"] == 1530 and r["zamanKayip"] == 13080 and r["toplamKayip"] == 14610)
    k("yillik 1.650.000", r["yillikDurus"] == 6600 * 250)
    k("hedefe fark negatif (74.0 < 85)", r["fark"] < 0 and r["farkDk"] > 0)
    k("virgullu ondalik (30,5)", pg.evaluate("window.OEE.sayi('30,5')") == 30.5)
    e1 = pg.evaluate("g=>window.OEE.hesapla(g)", {**G, "planli": 0})
    k("planli 0 -> hata", "hata" in e1)
    e2 = pg.evaluate("g=>window.OEE.hesapla(g)", {**G, "durus": 420})
    k("duruş>=planli -> hata", "hata" in e2)
    e3 = pg.evaluate("g=>window.OEE.hesapla(g)", {**G, "hatali": 700})
    k("hatali>toplam -> hata", "hata" in e3)
    e4 = pg.evaluate("g=>window.OEE.hesapla(g)", {**G, "cevrim": ""})
    k("bos cevrim -> hata", "hata" in e4)
    e5 = pg.evaluate("g=>window.OEE.hesapla(g)", {**G, "cevrim": 60})
    k("P>1 uyari (performans + negatif hiz kaybi)", e5["P"] > 1 and len(e5["uyari"]) == 2 and e5["kayip"]["hiz"] < 0)
    e6 = pg.evaluate("g=>window.OEE.hesapla(g)", {**G, "toplam": 0, "hatali": 0})
    k("toplam 0 cokmez, OEE 0", e6["OEE"] == 0 and len(e6["uyari"]) == 1)
    e7 = pg.evaluate("g=>window.OEE.hesapla(g)", {k_: v for k_, v in G.items() if k_ not in ("dkMaliyet", "hurdaMaliyet", "yilVardiya", "hedef")})
    k("maliyet alanlari bos -> 0, hedef 85", e7["toplamKayip"] == 0 and e7["hedef"] == 85)
    # ---- v1.1: kayip selalesi, tam fiyatlama, kaybedilen adet
    kp = r["kayip"]
    k("selale ornek: durus 55", math.isclose(kp["durus"], 55))
    k("selale ornek: hiz 45", math.isclose(kp["hiz"], 45))
    k("selale ornek: kalite 9", math.isclose(kp["kalite"], 9))
    k("selale ornek: degerli 311", math.isclose(kp["deger"], 311))
    k("selale toplami = planli (420)", math.isclose(kp["durus"] + kp["hiz"] + kp["kalite"] + kp["deger"], 420))
    for ad, gg in (("farkli girdi A", {**G, "planli": 480, "durus": 30, "cevrim": 20, "toplam": 1200, "hatali": 40}),
                   ("farkli girdi B", {**G, "planli": 300, "durus": 0, "cevrim": 45, "toplam": 300, "hatali": 0}),
                   ("P>1 (negatif hiz) yine de planliya esit", {**G, "cevrim": 60}),
                   ("toplam 0", {**G, "toplam": 0, "hatali": 0})):
        rr = pg.evaluate("g=>window.OEE.hesapla(g)", gg)
        kq = rr["kayip"]
        k("selale toplami = planli: " + ad, math.isclose(kq["durus"] + kq["hiz"] + kq["kalite"] + kq["deger"], kq["planli"], abs_tol=1e-9))
    k("hiz kaybi fiyati 45*120=5400", r["hizMaliyet"] == 5400)
    k("kalite kaybi fiyati 9*120=1080", r["kaliteMaliyet"] == 1080)
    k("duruş fiyati 6600", r["durusMaliyet"] == 6600)
    k("zaman kaybi = (55+45+9)*120", r["zamanKayip"] == 109 * 120)
    k("hurda malzeme ayri: 18*85 (zamana eklenmedi)", r["hurdaMaliyet"] == 1530 and r["toplamKayip"] == r["zamanKayip"] + r["hurdaMaliyet"])
    k("kaybedilen adet = (420-311)*60/30 = 218", math.isclose(r["kaybedilenAdet"], 218))
    k("kaybedilen adet = kapasite - iyi adet (840-622)", math.isclose(r["kaybedilenAdet"], 420 * 60 / 30 - 622))
    k("yillik toplam = toplam*250", r["yillikToplam"] == 14610 * 250)
    k("negatif hiz fiyatlanmaz", e5["hizMaliyet"] == 0)
    k("OEE degerli/planli ile tutarli (311/420)", math.isclose(r["OEE"], 311 / 420))
    mt = pg.evaluate("g=>window.OEE.metin(g)", G)
    k("kopya metni: sayilar + selale", "OEE" in mt and "311" in mt and "218" in mt and "14.610" in mt.replace("\u202f", ".").replace(" ", "") or "14610" in mt.replace(".", "").replace(" ", ""), mt)
    k("kopya metni gecersizde null", pg.evaluate("g=>window.OEE.metin(g)", {**G, "planli": 0}) is None)
    # arayuz    # arayuz
    k("acilista OEE gosteriliyor", "74" in pg.inner_text("#oeeDeger"), pg.inner_text("#oeeDeger"))
    pg.fill("#durus", "500")
    k("hata mesaji gorunur", "eşit ya da büyük" in pg.inner_text("#uyari") and pg.inner_text("#oeeDeger") == "–")
    pg.click("#ornek")
    k("ornek veri geri getirir", "74" in pg.inner_text("#oeeDeger") and pg.inner_text("#uyari") == "")
    pg.click("#temizle")
    k("temizle: hata, cokme yok", pg.inner_text("#oeeDeger") == "–")
    pg.click("#ornek")
    lej = pg.inner_text("#lej")
    k("selale arayuzde 4 dilim + dk + %", pg.locator("#sel > i").count() == 4 and "311" in lej and "55" in lej and "45" in lej and "%" in lej, lej)
    wsum = pg.evaluate("[...document.querySelectorAll('#sel > i')].reduce((a,e)=>a+parseFloat(e.style.width),0)")
    k("selale dilim yuzdeleri toplami 100", abs(wsum - 100) < 1e-3, str(wsum))
    k("legend renk disinda ad da var (erisilebilir)", all(w in lej for w in ("Değerli süre", "Kalite kaybı", "Hız kaybı", "Duruş")))
    k("kaybedilen adet gorunur", "218" in pg.inner_text("#kadet"), pg.inner_text("#kadet"))
    k("hurda ayri satir gorunur", "1.530" in pg.inner_text("#hm") and "14.610" in pg.inner_text("#tk"), pg.inner_text("#hm") + "|" + pg.inner_text("#tk"))
    k("kopyala ve yazdir dugmeleri var", pg.locator("#kopya").count() == 1 and pg.locator("#yazdir").count() == 1)
    pg.evaluate("(()=>{window.__yaz=0; window.print=()=>{window.__yaz++}; return 1})()")
    pg.click("#yazdir")
    k("yazdir window.print cagirir", pg.evaluate("window.__yaz") == 1)
    pg.emulate_media(media="print")
    k("yazdirma stili: dugmeler gizli", pg.evaluate("getComputedStyle(document.querySelector('.dugmeler')).display") == "none")
    k("yazdirma stili: sonuc gorunur", pg.is_visible("#oeeDeger") and pg.is_visible("#sel"))
    import io
    from pypdf import PdfReader
    pdf = pg.pdf(format="A4", print_background=True)   # print medya aktifken
    pg.emulate_media(media="screen")
    k("yazdirma ciktisi 1 sayfa A4", len(PdfReader(io.BytesIO(pdf)).pages) == 1, str(len(PdfReader(io.BytesIO(pdf)).pages)))
    pg.set_viewport_size({"width": 390, "height": 844})
    k("tasma yok (390px)", pg.evaluate("document.documentElement.scrollWidth<=390"))
    k("aria-live sonuc bolumunde", pg.locator("section[aria-live=polite]").count() == 1)
    k("agdan istek yok (veri cikmaz)", not ag, str(ag))
    k("konsol hata 0", not kon, str(kon))
    pg.click("#ornek")
    pg.screenshot(path=str(Path(__file__).resolve().parent.parent / "docs" / "ekran_mobil.png"), full_page=True)
    pg2 = b.new_context(viewport={"width": 1280, "height": 800}).new_page()
    pg2.goto(URL)
    pg2.screenshot(path=str(Path(__file__).resolve().parent.parent / "docs" / "ekran_masaustu.png"))
    b.close()
print("SONUC:", "YESIL" if not hata else f"{len(hata)} HATA {hata}")
sys.exit(1 if hata else 0)

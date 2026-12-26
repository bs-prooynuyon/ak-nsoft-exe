# Hızlı Fiyat - masaüstü uygulaması
# Wolvox'tan aldığınız Excel dosyasını okur, telefondan gelen yazdırma isteklerini
# ekranda gösterir, onayınızla 58x40 etiketi Argox yazıcıdan basar.
# Wolvox'un veritabanına dokunmaz.
import csv, io, json, os, queue, socket, subprocess, sys, threading, time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs
from PIL import Image, ImageDraw, ImageFont

FROZEN = getattr(sys, "frozen", False)
BASE = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
RES = getattr(sys, "_MEIPASS", BASE)
CFGYOL = os.path.join(BASE, "config.json")
CFG = {"port": 8765, "token": "degistir", "printer": "", "dosya": "",
       "sutun": {"barkod": "", "ad": "", "fiyat": ""},
       "otomatik_yazdir": False, "alt_yazi": "ŞİRİN BEBE VE İÇ GİYİM", "dry_run": False,
       "kaynak": "firebird", "fb_host": "127.0.0.1", "fb_port": 3050,
       "fb_yol": r"D:\AKINSOFT\Wolvox8\Database_FB\100\2020\WOLVOX.FDB",
       "fb_user": "SYSDBA", "fb_pass": "masterkey", "fb_charset": "WIN1254", "fb_fiyat": ""}
def cfg_yukle():
    try: CFG.update(json.load(open(CFGYOL, encoding="utf-8")))
    except (FileNotFoundError, ValueError): pass
def cfg_kaydet():
    json.dump(CFG, open(CFGYOL, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

# ================= Etiket çizimi (58x40 mm, 203 dpi) =================
K = 203 / 96
def px(v): return round(v * K)
W, H = 464, 320
def font(bold, size):
    adlar = (["tahomabd.ttf", "arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"] if bold
             else ["tahoma.ttf", "arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"])
    for a in adlar:
        try: return ImageFont.truetype(a, size)
        except OSError: pass
    return ImageFont.load_default()
def fiyat_yaz(v): return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
L = ["0001101","0011001","0010011","0111101","0100011","0110001","0101111","0111011","0110111","0001011"]
R = [s.translate(str.maketrans("01", "10")) for s in L]
G = [s[::-1] for s in R]
PAR = ["LLLLLL","LLGLGG","LLGGLG","LLGGGL","LGLLGG","LGGLLG","LGGGLL","LGLGLG","LGLGGL","LGGLGL"]
def ean13_bits(kod):
    if len(kod) == 12 and kod.isdigit(): kod = "0" + kod      # UPC-A
    if not (len(kod) == 13 and kod.isdigit()): return None
    p = PAR[int(kod[0])]; b = "101"
    for i in range(6): b += (L if p[i] == "L" else G)[int(kod[i + 1])]
    b += "01010"
    for i in range(7, 13): b += R[int(kod[i])]
    return b + "101"
def sigdir(d, text, bold, boyut, maks, min_boyut=10):
    while boyut > min_boyut and d.textlength(text, font=font(bold, boyut)) > maks: boyut -= 1
    return font(bold, boyut)
def etiket_ciz(u):
    img = Image.new("L", (W, H), 255); d = ImageDraw.Draw(img)
    d.text((px(8), px(8)), u["ad"], font=sigdir(d, u["ad"], True, px(12), px(202)), fill=0)
    f = font(True, px(35)); fy = fiyat_yaz(u["fiyat"])
    d.text((px(15), px(25)), fy, font=f, fill=0)
    d.text((px(15) + d.textlength(fy, font=f) + px(3), px(27)), "TL", font=font(True, px(21)), fill=0)
    ac = CFG.get("alt_yazi", "")
    if ac: d.text((px(16), px(68)), ac, font=sigdir(d, ac, False, px(16), px(202)), fill=0)
    bits = ean13_bits(u["barkod"]); m = 3; y = px(94); bh = px(26)
    if bits:
        x0 = px(8) + (px(180) - len(bits) * m) // 2
        for i, c in enumerate(bits):
            if c == "1": d.rectangle((x0 + i * m, y, x0 + i * m + m - 1, y + bh), fill=0)
    b = u["barkod"]
    no = f"{b[0]} {b[1:]}" if bits and len(b) == 13 else b
    fn = font(True, px(15)); tw = d.textlength(no, font=fn)
    d.text((px(8) + (px(180) - tw) / 2, y + bh + 4), no, font=fn, fill=0)
    return img

# ================= Ürün listesi (Excel/CSV) =================
VERI = {"u": {}, "bas": [], "mt": 0.0, "yol": "", "uyari": "", "rapor": ""}
KILIT = threading.RLock()
def tr(s):
    s = str(s).replace("İ", "i").replace("I", "ı").lower()
    return s.translate(str.maketrans("ışğüöç", "isguoc")).strip()
def metin(v):
    if isinstance(v, float): return str(int(v)) if v == int(v) else str(v)
    return str(v if v is not None else "").strip()
def sayi(v):
    if isinstance(v, (int, float)): return float(v)
    s = str(v or "").strip().replace("TL", "").replace(" ", "")
    if "," in s: s = s.replace(".", "").replace(",", ".")
    try: return float(s or 0)
    except ValueError: return 0.0
def tabloyu_oku(yol):
    uz = os.path.splitext(yol)[1].lower()
    if uz == ".xls":
        import xlrd
        sh = xlrd.open_workbook(yol).sheet_by_index(0)
        satir = [sh.row_values(i) for i in range(sh.nrows)]
    elif uz in (".xlsx", ".xlsm"):
        import openpyxl
        ws = openpyxl.load_workbook(yol, read_only=True, data_only=True).active
        satir = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        ham = open(yol, "rb").read()
        try: t = ham.decode("utf-8-sig")
        except UnicodeDecodeError: t = ham.decode("cp1254")
        ilk = t.split("\n")[0]
        satir = list(csv.reader(io.StringIO(t), delimiter=";" if ilk.count(";") >= ilk.count(",") else ","))
    if not satir: raise ValueError("Dosya boş")
    return [metin(h) for h in satir[0]], satir[1:]
def tahmin(bas):
    n = [(h, tr(h)) for h in bas]
    def ilk(f): return next((h for h, k in n if f(k)), "")
    return {
        "barkod": ilk(lambda k: k.startswith("barkod")) or ilk(lambda k: "barkod" in k),
        "ad": ilk(lambda k: k == "stok adi") or ilk(lambda k: "adi" in k and "dis" not in k),
        "fiyat": ilk(lambda k: "satis fiyat" in k and "kdv" not in k) or ilk(lambda k: "satis fiyat" in k)
                 or ilk(lambda k: k.startswith("ksf")) or ilk(lambda k: "fiyat" in k and "env" not in k and "alis" not in k),
    }

STATE = os.path.join(BASE, "state.json")
def durum_yukle():
    try: return json.load(open(STATE, encoding="utf-8"))
    except (FileNotFoundError, ValueError): return {}
def durum_kaydet(s): json.dump(s, open(STATE, "w", encoding="utf-8"), ensure_ascii=False)
def zenginlestir(veri, sutun):
    s = durum_yukle()
    if s.get("_sutun") != sutun: s = {"_sutun": sutun, "u": {}}
    st = s.setdefault("u", {}); ilk = not st; now = time.time()
    for b, u in veri.items():
        k = st.get(b)
        if k is None:
            k = st[b] = {"fiyat": u["fiyat"], "eski": u["fiyat"], "tarih": 0 if ilk else now, "basildi": ilk}
        elif abs(k["fiyat"] - u["fiyat"]) > 0.001:
            k.update(eski=k["fiyat"], fiyat=u["fiyat"], tarih=now, basildi=False)
        u["eski"] = k["eski"]; u["basildi"] = k["basildi"]
        u["gun"] = 999 if k["tarih"] == 0 else int((now - k["tarih"]) // 86400)
    durum_kaydet(s)
def isaretle_basildi(b):
    s = durum_yukle(); st = s.get("u", {})
    if b in st: st[b]["basildi"] = True; durum_kaydet(s)
    with KILIT:
        if b in VERI["u"]: VERI["u"][b]["basildi"] = True

def yukle(yol):
    """Dosyayı okur, ürün listesini günceller. Sorun varsa VERI['uyari'] doldurulur."""
    bas, satirlar = tabloyu_oku(yol)
    es = CFG["sutun"]; t = tahmin(bas)
    for k in ("barkod", "ad", "fiyat"):
        if es.get(k) not in bas: es[k] = t[k]
    with KILIT:
        VERI.update(bas=bas, yol=yol, mt=os.path.getmtime(yol))
    if not (es["barkod"] and es["ad"] and es["fiyat"]):
        eksik = "satış fiyatı" if not es["fiyat"] else ("barkod" if not es["barkod"] else "ürün adı")
        VERI["uyari"] = (f"Bu dosyada {eksik} sütunu bulunamadı. Wolvox'ta satış fiyatını da içeren bir liste alın "
                         f"veya aşağıdan doğru sütunu seçin.")
        VERI["rapor"] = ""; return
    ix = {h: i for i, h in enumerate(bas)}
    ib, ia, ifi = ix[es["barkod"]], ix[es["ad"]], ix[es["fiyat"]]
    iak = next((i for h, i in ix.items() if tr(h) == "aktif"), None)
    veri = {}; bos = tekrar = sifir = pasif = 0
    for r in satirlar:
        r = list(r) + [""] * (len(bas) - len(r))
        b = metin(r[ib])
        if not b: bos += 1; continue
        if iak is not None and tr(metin(r[iak])) == "hayir": pasif += 1; continue
        if b in veri: tekrar += 1; continue
        f = sayi(r[ifi])
        if f == 0: sifir += 1
        veri[b] = {"barkod": b, "ad": metin(r[ia]), "fiyat": f}
    zenginlestir(veri, es["fiyat"]); CFG["kaynak"] = "excel"; cfg_kaydet()
    ek = []
    if bos: ek.append(f"{bos} satırda barkod yok")
    if tekrar: ek.append(f"{tekrar} tekrar eden barkod atlandı")
    if pasif: ek.append(f"{pasif} pasif ürün atlandı")
    if sifir: ek.append(f"{sifir} ürünün fiyatı 0")
    with KILIT:
        VERI.update(u=veri, uyari="", rapor=f"{len(veri)} ürün yüklendi" + ("  ·  " + ", ".join(ek) if ek else ""))

# ================= Wolvox Firebird veritabanı (yalnızca okuma) =================
import re
IDENT = re.compile(r"^[A-Z0-9_$]+$")
def fb_baglan():
    import firebirdsql
    return firebirdsql.connect(host=CFG["fb_host"], port=int(CFG["fb_port"]), database=CFG["fb_yol"],
                               user=CFG["fb_user"], password=CFG["fb_pass"], charset=CFG.get("fb_charset", "WIN1254"))
def fb_hata(e):
    t = str(e); k = t.lower()
    if "refused" in k or "10061" in t or "timed out" in k or "getaddrinfo" in k or "unreachable" in k:
        return (f"Firebird sunucusuna bağlanılamadı ({CFG['fb_host']}:{CFG['fb_port']}). Wolvox'un Firebird servisi çalışıyor mu? "
                f"Veritabanı başka bir bilgisayardaysa üstteki Sunucu kutusuna o bilgisayarın adresini yazın.")
    if "password" in k or "user name" in k or "login" in k or "authenticat" in k:
        return "Firebird kullanıcı adı veya şifresi kabul edilmedi. config.json içindeki fb_user / fb_pass değerlerini kontrol edin."
    if "i/o error" in k or "cannot open" in k or "unavailable database" in k or "file" in k and "not" in k:
        return "Veritabanı dosyası açılamadı: " + CFG["fb_yol"] + ". Yol doğru mu? (Sunucu başka bilgisayardaysa yol, o bilgisayardaki yoldur.)  Ayrıntı: " + t
    return t
def fb_sutunlar(cur, tablo):
    cur.execute("select trim(rdb$field_name) from rdb$relation_fields where rdb$relation_name=? order by rdb$field_position", (tablo,))
    return [metin(r[0]).upper() for r in cur.fetchall()]
def fb_fiyat_listeleri(cur):
    cur.execute("select trim(TANIMI), count(*), sum(case when FIYATI>0 then 1 else 0 end) from STOK_FIYAT group by TANIMI")
    return sorted(((metin(a), int(b or 0), int(c or 0)) for a, b, c in cur.fetchall()), key=lambda x: -x[2])
def liste_tahmin(l):
    n = [(t, tr(t)) for t, a, d in l if d > 0]
    for ok in (lambda k: "satis fiyat" in k and "1" in k, lambda k: "satis" in k, lambda k: "perakende" in k):
        for t, k in n:
            if ok(k): return t
    return n[0][0] if n else (l[0][0] if l else "")
def pasif_mi(v):
    if v is None: return False
    if isinstance(v, (int, float)): return v == 0
    return tr(v) in ("hayir", "h", "0", "f", "n", "false", "pasif")
def fb_ek_barkod_tablolari(cur):
    cur.execute("select trim(rdb$relation_name), trim(rdb$field_name) from rdb$relation_fields where rdb$field_name starting with 'BARKOD'")
    sonuc = []
    for t, c in cur.fetchall():
        t, c = metin(t).upper(), metin(c).upper()
        if t in ("STOK",) or t.startswith(("RDB$", "MON$")) or not IDENT.match(t) or not IDENT.match(c): continue
        if "BLSTKODU" in fb_sutunlar(cur, t): sonuc.append((t, c))
    return sonuc
def fb_oku():
    try: c = fb_baglan()
    except Exception as e: raise RuntimeError(fb_hata(e))
    cur = c.cursor()
    try:
        sc = fb_sutunlar(cur, "STOK")
        if not sc: raise RuntimeError("Bu veritabanında STOK tablosu yok. Doğru WOLVOX.FDB dosyasını seçtiniz mi?")
        ad = next((k for k in ("STOK_ADI", "ADI", "STOKADI") if k in sc), None)
        if not ({"BLKODU", "BARKODU"} <= set(sc) and ad):
            raise RuntimeError("STOK tablosunun sütunları beklenenden farklı: " + ", ".join(sc[:40]) + "  → 'Tanı raporu' düğmesine basıp tani.txt dosyasını bana gönderin.")
        fc = fb_sutunlar(cur, "STOK_FIYAT")
        if not {"BLSTKODU", "TANIMI", "FIYATI"} <= set(fc):
            raise RuntimeError("STOK_FIYAT tablosu beklenenden farklı: " + ", ".join(fc) + "  → 'Tanı raporu' düğmesine basıp tani.txt dosyasını bana gönderin.")
        listeler = fb_fiyat_listeleri(cur)
        tanim = CFG.get("fb_fiyat", "")
        if tanim not in [x[0] for x in listeler]: tanim = liste_tahmin(listeler); CFG["fb_fiyat"] = tanim
        if not tanim: raise RuntimeError("STOK_FIYAT tablosunda hiç fiyat listesi bulunamadı.")
        cur.execute("select BLSTKODU, FIYATI from STOK_FIYAT where TANIMI=?", (tanim,))
        fiyat = {}
        for blk, fy in cur.fetchall(): fiyat.setdefault(blk, sayi(fy))
        cur.execute(f"select BLKODU, BARKODU, {ad}{', AKTIF' if 'AKTIF' in sc else ''} from STOK")
        veri, bilgi = {}, {}; bos = tekrar = sifir = pasif = 0
        for r in cur.fetchall():
            blk, b, a = r[0], metin(r[1]), metin(r[2])
            if len(r) > 3 and pasif_mi(r[3]): pasif += 1; continue
            fy = fiyat.get(blk, 0.0); bilgi[blk] = (a, fy)
            if not b: bos += 1; continue
            if b in veri: tekrar += 1; continue
            if fy == 0: sifir += 1
            veri[b] = {"barkod": b, "ad": a, "fiyat": fy}
        ek_say = 0
        for t, col in fb_ek_barkod_tablolari(cur):
            try:
                cur.execute(f"select BLSTKODU, {col} from {t}")
                for blk, eb in cur.fetchall():
                    eb = metin(eb)
                    if eb and eb not in veri and blk in bilgi:
                        veri[eb] = {"barkod": eb, "ad": bilgi[blk][0], "fiyat": bilgi[blk][1]}; ek_say += 1
            except Exception: pass
        zenginlestir(veri, "fb:" + tanim); CFG["kaynak"] = "firebird"; cfg_kaydet()
        ek = []
        if bos: ek.append(f"{bos} ürünün barkodu yok")
        if tekrar: ek.append(f"{tekrar} tekrar eden barkod atlandı")
        if pasif: ek.append(f"{pasif} pasif ürün atlandı")
        if sifir: ek.append(f"{sifir} ürünün seçili listede fiyatı yok/0")
        if ek_say: ek.append(f"{ek_say} ek barkod eklendi")
        with KILIT:
            VERI.update(u=veri, uyari="", fb_listeler=listeler,
                        rapor=f"Wolvox'tan {len(veri)} barkod okundu · fiyat listesi: {tanim}" + ("  ·  " + ", ".join(ek) if ek else ""))
    finally:
        try: c.close()
        except Exception: pass
def fb_tani():
    """Tablo/sütun yapısını ve birkaç örnek satırı tani.txt'ye yazar (yalnızca okuma)."""
    out = []; yol = os.path.join(BASE, "tani.txt")
    def yaz(x=""): out.append(str(x))
    try:
        c = fb_baglan(); cur = c.cursor()
    except Exception as e:
        yaz("BAĞLANTI HATASI: " + fb_hata(e)); yaz("Ham hata: " + repr(e))
        open(yol, "w", encoding="utf-8").write("\n".join(out)); return yol
    try:
        try:
            cur.execute("select rdb$get_context('SYSTEM','ENGINE_VERSION') from rdb$database"); yaz("Firebird sürümü: " + metin(cur.fetchone()[0]))
        except Exception as e: yaz("Sürüm okunamadı: " + str(e))
        cur.execute("select trim(rdb$relation_name) from rdb$relations where coalesce(rdb$system_flag,0)=0 and rdb$view_blr is null order by 1")
        tablolar = [metin(r[0]).upper() for r in cur.fetchall()]
        yaz(f"Toplam tablo: {len(tablolar)}")
        ilgili = [t for t in tablolar if any(k in t for k in ("STOK", "FIYAT", "BARKOD", "BIRIM", "KDV"))]
        yaz("Stok/fiyat/barkodla ilgili tablolar: " + ", ".join(ilgili)); yaz()
        incele = ["STOK", "STOK_FIYAT"] + [t for t, _ in fb_ek_barkod_tablolari(cur)]
        gor = set()
        for t in incele:
            if t in gor or t not in tablolar or not IDENT.match(t): continue
            gor.add(t); yaz("=" * 60); yaz("TABLO " + t)
            cur.execute("select trim(rf.rdb$field_name), f.rdb$field_type, f.rdb$field_scale from rdb$relation_fields rf join rdb$fields f on f.rdb$field_name=rf.rdb$field_source where rf.rdb$relation_name=? order by rf.rdb$field_position", (t,))
            yaz("Sütunlar: " + ", ".join(f"{metin(a)}({b}/{sc})" for a, b, sc in cur.fetchall()))
            try:
                cur.execute(f"select first 5 * from {t}")
                kol = [d[0] for d in cur.description]
                for r in cur.fetchall(): yaz(" | ".join(f"{k}={str(v)[:40]}" for k, v in zip(kol, r)))
            except Exception as e: yaz("Örnek satır okunamadı: " + str(e))
        yaz("=" * 60)
        try:
            yaz("Fiyat listeleri (ad, kayıt, fiyatı>0 olan): " + "; ".join(f"{a} ({b}, {d})" for a, b, d in fb_fiyat_listeleri(cur)))
        except Exception as e: yaz("Fiyat listeleri okunamadı: " + str(e))
    finally:
        try: c.close()
        except Exception: pass
    open(yol, "w", encoding="utf-8").write("\n".join(out)); return yol

# ================= Yazdırma =================
def yazicilar():
    try:
        import win32print
        return [p[2] for p in win32print.EnumPrinters(2)]
    except Exception: return []
def yazdir(imgler):
    if CFG.get("dry_run"):
        os.makedirs(os.path.join(BASE, "cikti"), exist_ok=True)
        for i, im in enumerate(imgler): im.save(os.path.join(BASE, "cikti", f"etiket_{int(time.time())}_{i}.png"))
        return
    import win32print, win32ui
    from PIL import ImageWin
    ad = CFG["printer"] or win32print.GetDefaultPrinter()
    dc = win32ui.CreateDC(); dc.CreatePrinterDC(ad); dc.StartDoc("Hizli Fiyat Etiket")
    w, h = dc.GetDeviceCaps(8), dc.GetDeviceCaps(10)
    for im in imgler:
        dc.StartPage(); ImageWin.Dib(im.convert("RGB")).draw(dc.GetHandleOutput(), (0, 0, w, h)); dc.EndPage()
    dc.EndDoc(); dc.DeleteDC()
def istegi_bas(ist):
    with KILIT: u = VERI["u"].get(ist["barkod"])
    u = u or {"barkod": ist["barkod"], "ad": ist["ad"], "fiyat": ist["fiyat"]}
    yazdir([etiket_ciz(u)] * ist["adet"])
    isaretle_basildi(ist["barkod"]); ist["durum"] = "Yazdırıldı"

# ================= Telefon sunucusu =================
GELEN = queue.Queue(); _id = [0]
class Isleyici(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def _cevap(self, kod, govde, tur="application/json"):
        if not isinstance(govde, bytes): govde = json.dumps(govde, ensure_ascii=False).encode("utf-8")
        self.send_response(kod)
        self.send_header("Content-Type", tur + ("; charset=utf-8" if "json" in tur else ""))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "X-Token, Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Content-Length", str(len(govde))); self.end_headers(); self.wfile.write(govde)
    def do_OPTIONS(self): self._cevap(204, b"")
    def _yetki(self, q):
        t = self.headers.get("X-Token") or (q.get("token") or [""])[0]
        if t != CFG["token"]: self._cevap(401, {"hata": "Şifre yanlış"}); return False
        return True
    def do_GET(self):
        u = urlparse(self.path); q = parse_qs(u.query)
        if not self._yetki(q): return
        with KILIT: veri = list(VERI["u"].values())
        if u.path == "/durum": return self._cevap(200, {"ok": True, "urun_sayisi": len(veri)})
        if u.path == "/urunler": return self._cevap(200, veri)
        if u.path == "/onizle":
            with KILIT: p = VERI["u"].get((q.get("barkod") or [""])[0])
            if not p: return self._cevap(404, {"hata": "Ürün bulunamadı"})
            b = io.BytesIO(); etiket_ciz(p).save(b, "PNG"); return self._cevap(200, b.getvalue(), "image/png")
        self._cevap(404, {"hata": "Yok"})
    def do_POST(self):
        u = urlparse(self.path)
        if not self._yetki({}): return
        if u.path != "/yazdir": return self._cevap(404, {"hata": "Yok"})
        try:
            g = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
            adet = max(1, min(500, int(g.get("adet", 1))))
            with KILIT: p = VERI["u"].get(str(g.get("barkod", "")))
            if not p: return self._cevap(404, {"hata": "Ürün listede yok: " + str(g.get("barkod", ""))})
            _id[0] += 1
            ist = {"id": _id[0], "saat": time.strftime("%H:%M:%S"), "barkod": p["barkod"], "ad": p["ad"],
                   "fiyat": p["fiyat"], "adet": adet, "durum": "Onay bekliyor"}
            GELEN.put(ist)
            self._cevap(200, {"ok": True, "adet": adet, "urun": p["ad"], "id": ist["id"],
                              "durum": "yazdirildi" if CFG["otomatik_yazdir"] else "bekliyor"})
        except Exception as e:
            self._cevap(500, {"hata": str(e)})
def yerel_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try: s.connect(("8.8.8.8", 80)); return s.getsockname()[0]
    except OSError: return "127.0.0.1"
    finally: s.close()
def sunucu_baslat():
    srv = ThreadingHTTPServer(("0.0.0.0", CFG["port"]), Isleyici)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv

# ================= Kısayollar =================
def kisayol(klasor, ad="Hızlı Fiyat"):
    if not FROZEN: raise RuntimeError("Kısayol sadece HizliFiyat.exe ile oluşturulabilir.")
    exe = sys.executable
    ps = (f'$d=[Environment]::GetFolderPath("{klasor}");$s=(New-Object -ComObject WScript.Shell).CreateShortcut("$d\\{ad}.lnk");'
          f'$s.TargetPath="{exe}";$s.WorkingDirectory="{BASE}";$s.IconLocation="{exe},0";$s.Save()')
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode != 0: raise RuntimeError(r.stderr.strip() or "Kısayol oluşturulamadı")

# ================= Pencere =================
class Uygulama:
    MAVI, ARKA, YAZI = "#2f5f94", "#eceef1", "#27303a"
    def __init__(self):
        import tkinter as tk
        from tkinter import ttk, filedialog, messagebox
        from PIL import ImageTk
        self.tk, self.ttk, self.fd, self.mb, self.ImageTk = tk, ttk, filedialog, messagebox, ImageTk
        r = self.r = tk.Tk(); r.title("Hızlı Fiyat"); r.geometry("920x780"); r.minsize(840, 720); r.configure(bg=self.ARKA)
        try: self.ikon = tk.PhotoImage(file=os.path.join(RES, "assets", "ikon.png")); r.iconphoto(True, self.ikon)
        except Exception: pass
        st = ttk.Style(r)
        try: st.theme_use("vista" if os.name == "nt" else "clam")
        except Exception: pass
        st.configure("Treeview", rowheight=26, font=("Segoe UI", 10)); st.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        self.istek = {}; self.bekleyen = 0; self.tick = 0; self.onizleme = None; self.sonuc = queue.Queue()
        self._ust()
        self.nb = ttk.Notebook(r); self.nb.pack(fill="x", padx=14, pady=(12, 0))
        self._wolvox(); self._liste(); self._istekler(); self._alt()
        r.protocol("WM_DELETE_WINDOW", self.kapat)
        self.yol_l.config(text=CFG["dosya"] or "Dosya seçilmedi")
        if CFG.get("kaynak") == "excel": self.nb.select(1); self.dosya_yukle(ilk=True)
        else: self.fb_yenile()
        r.after(700, self.dongu)

    def _ust(self):
        tk, ttk = self.tk, self.ttk
        f = tk.Frame(self.r, bg=self.MAVI, padx=16, pady=12); f.pack(fill="x")
        tk.Label(f, text="Hızlı Fiyat", bg=self.MAVI, fg="white", font=("Segoe UI", 18, "bold")).grid(row=0, column=0, sticky="w")
        self.adres = f"http://{yerel_ip()}:{CFG['port']}"
        tk.Label(f, text="Telefona bu adresi yazın:", bg=self.MAVI, fg="#dbe6f3", font=("Segoe UI", 10)).grid(row=0, column=1, padx=(40, 6), sticky="e")
        tk.Label(f, text=self.adres, bg=self.MAVI, fg="white", font=("Consolas", 13, "bold")).grid(row=0, column=2, sticky="w")
        ttk.Button(f, text="Kopyala", command=self.kopyala).grid(row=0, column=3, padx=8)
        tk.Label(f, text="Şifre:", bg=self.MAVI, fg="#dbe6f3", font=("Segoe UI", 10)).grid(row=1, column=1, sticky="e", padx=(40, 6), pady=(8, 0))
        self.sifre = tk.StringVar(value=CFG["token"])
        e = ttk.Entry(f, textvariable=self.sifre, width=22); e.grid(row=1, column=2, sticky="w", pady=(8, 0))
        e.bind("<FocusOut>", lambda _e: self.sifre_kaydet()); e.bind("<Return>", lambda _e: self.sifre_kaydet())
        f.columnconfigure(1, weight=1)

    def _wolvox(self):
        tk, ttk = self.tk, self.ttk
        f = ttk.Frame(self.nb, padding=10); self.nb.add(f, text="  Wolvox veritabanı (canlı)  ")
        self.fb_yol_l = ttk.Label(f, text=CFG["fb_yol"], wraplength=560); self.fb_yol_l.grid(row=0, column=0, sticky="w")
        b = ttk.Frame(f); b.grid(row=0, column=1, sticky="e")
        ttk.Button(b, text="WOLVOX.FDB seç…", command=self.fb_sec).pack(side="left", padx=4)
        self.fb_btn = ttk.Button(b, text="Veritabanından yenile", command=self.fb_yenile); self.fb_btn.pack(side="left")
        f.columnconfigure(0, weight=1)
        self.fb_durum = ttk.Label(f, text="", wraplength=820, font=("Segoe UI", 10, "bold")); self.fb_durum.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self.fb_uyari = tk.Label(f, text="", fg="#c0392b", wraplength=820, justify="left", font=("Segoe UI", 10, "bold")); self.fb_uyari.grid(row=2, column=0, columnspan=2, sticky="w")
        c = ttk.Frame(f); c.grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(c, text="Sunucu:").pack(side="left")
        self.fb_host = tk.StringVar(value=CFG["fb_host"]); e = ttk.Entry(c, textvariable=self.fb_host, width=16); e.pack(side="left", padx=(6, 14))
        e.bind("<FocusOut>", lambda _e: self.fb_host_kaydet())
        ttk.Label(c, text="Fiyat listesi:").pack(side="left")
        self.fb_cb = ttk.Combobox(c, state="readonly", width=30); self.fb_cb.pack(side="left", padx=6)
        if CFG.get("fb_fiyat"): self.fb_cb.set(CFG["fb_fiyat"])
        self.fb_cb.bind("<<ComboboxSelected>>", lambda _e: self.fb_liste_sec())
        ttk.Button(c, text="Tanı raporu oluştur", command=self.fb_tani_yap).pack(side="left", padx=12)
        ttk.Label(f, text="Program Wolvox'a yazmaz, yalnızca okur. Fiyat listesi: etikete basılacak KDV dahil satış fiyatını seçin.",
                  foreground="#6b7683").grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))

    def arka(self, is_fn, bitince):
        def w():
            try: s = is_fn(); self.sonuc.put(lambda: bitince(s, None))
            except Exception as e: self.sonuc.put(lambda e=e: bitince(None, e))
        threading.Thread(target=w, daemon=True).start()
    def fb_host_kaydet(self):
        CFG["fb_host"] = self.fb_host.get().strip() or "127.0.0.1"; cfg_kaydet()
    def fb_sec(self):
        y = self.fd.askopenfilename(title="WOLVOX.FDB dosyasını seçin", filetypes=[("Firebird veritabanı", "*.fdb *.FDB"), ("Tümü", "*.*")])
        if y:
            CFG["fb_yol"] = y.replace("/", "\\") if os.name == "nt" else y; cfg_kaydet()
            self.fb_yol_l.config(text=CFG["fb_yol"]); self.fb_yenile()
    def fb_liste_sec(self):
        CFG["fb_fiyat"] = self.fb_cb.get().split("  [")[0]; cfg_kaydet(); self.fb_yenile()
    def fb_yenile(self):
        self.fb_host_kaydet(); self.fb_btn.config(state="disabled")
        self.fb_durum.config(text="Wolvox veritabanı okunuyor...", foreground="#2f5f94"); self.fb_uyari.config(text="")
        def bitti(_, e):
            self.fb_btn.config(state="normal")
            if e: self.fb_durum.config(text="Okunamadı", foreground="#c0392b"); self.fb_uyari.config(text=str(e)); return
            self.fb_durum.config(text=VERI["rapor"], foreground="#3d7a57")
            self.fb_cb["values"] = [f"{a}  [{d} ürün fiyatlı]" for a, n, d in VERI.get("fb_listeler", [])]
            self.fb_cb.set(CFG["fb_fiyat"])
        self.arka(fb_oku, bitti)
    def fb_tani_yap(self):
        self.fb_host_kaydet(); self.fb_durum.config(text="Tanı raporu hazırlanıyor...", foreground="#2f5f94")
        def bitti(yol, e):
            if e: self.fb_durum.config(text="Rapor oluşturulamadı", foreground="#c0392b"); self.fb_uyari.config(text=str(e)); return
            self.fb_durum.config(text="Rapor hazır: " + yol, foreground="#3d7a57")
            try: os.startfile(yol)
            except Exception: pass
            self.mb.showinfo("Hızlı Fiyat", "tani.txt dosyası oluşturuldu:\n" + yol + "\n\nBu dosyayı bana gönderin (içinde sadece tablo yapısı ve birkaç örnek ürün var).")
        self.arka(fb_tani, bitti)

    def _liste(self):
        tk, ttk = self.tk, self.ttk
        f = ttk.Frame(self.nb, padding=10); self.nb.add(f, text="  Excel dosyası  ")
        self.yol_l = ttk.Label(f, text="Dosya seçilmedi", wraplength=560); self.yol_l.grid(row=0, column=0, sticky="w")
        b = ttk.Frame(f); b.grid(row=0, column=1, sticky="e")
        ttk.Button(b, text="Excel dosyası seç…", command=self.dosya_sec).pack(side="left", padx=4)
        ttk.Button(b, text="Yenile", command=self.dosya_yukle).pack(side="left")
        f.columnconfigure(0, weight=1)
        self.durum_l = ttk.Label(f, text="", font=("Segoe UI", 10, "bold")); self.durum_l.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self.uyari_l = tk.Label(f, text="", fg="#c0392b", wraplength=820, justify="left", font=("Segoe UI", 10, "bold")); self.uyari_l.grid(row=2, column=0, columnspan=2, sticky="w")
        c = ttk.Frame(f); c.grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self.cb = {}
        for i, (k, ad) in enumerate((("barkod", "Barkod sütunu"), ("ad", "Ürün adı sütunu"), ("fiyat", "Satış fiyatı sütunu (KDV dahil)"))):
            ttk.Label(c, text=ad).grid(row=0, column=i, sticky="w", padx=(0 if i == 0 else 12, 0))
            x = ttk.Combobox(c, state="readonly", width=26); x.grid(row=1, column=i, sticky="w", padx=(0 if i == 0 else 12, 0))
            x.bind("<<ComboboxSelected>>", lambda _e, k=k: self.sutun_sec(k)); self.cb[k] = x
        a = ttk.Frame(f); a.grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(a, text="Etiket alt yazısı:").pack(side="left")
        self.alt = tk.StringVar(value=CFG["alt_yazi"]); e = ttk.Entry(a, textvariable=self.alt, width=34); e.pack(side="left", padx=6)
        e.bind("<FocusOut>", lambda _e: self.alt_kaydet()); e.bind("<Return>", lambda _e: self.alt_kaydet())
        k = ttk.Frame(f); k.grid(row=5, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(k, text="Ürün kontrol (barkod veya ad):").pack(side="left")
        self.kt = tk.StringVar(); e2 = ttk.Entry(k, textvariable=self.kt, width=28); e2.pack(side="left", padx=6)
        e2.bind("<Return>", lambda _e: self.kontrol()); ttk.Button(k, text="Kontrol et", command=self.kontrol).pack(side="left")
        self.kon_l = ttk.Label(f, text="", wraplength=820); self.kon_l.grid(row=6, column=0, columnspan=2, sticky="w", pady=(4, 0))

    def _istekler(self):
        tk, ttk = self.tk, self.ttk
        f = ttk.LabelFrame(self.r, text=" Telefondan gelen yazdırma istekleri ", padding=10); f.pack(fill="both", expand=True, padx=14, pady=12)
        sag = ttk.Frame(f); sag.pack(side="right", padx=(12, 0), anchor="n")
        sol = ttk.Frame(f); sol.pack(side="left", fill="both", expand=True)
        cols = ("saat", "urun", "barkod", "fiyat", "adet", "durum")
        self.tv = ttk.Treeview(sol, columns=cols, show="headings", selectmode="extended", height=8)
        for c, t, w in (("saat", "Saat", 65), ("urun", "Ürün", 170), ("barkod", "Barkod", 110), ("fiyat", "Fiyat", 75), ("adet", "Adet", 45), ("durum", "Durum", 105)):
            self.tv.heading(c, text=t); self.tv.column(c, width=w, anchor="w")
        self.tv.tag_configure("bekle", background="#fff4cf"); self.tv.tag_configure("tamam", foreground="#3d7a57"); self.tv.tag_configure("hata", foreground="#c0392b")
        self.tv.pack(fill="both", expand=True); self.tv.bind("<<TreeviewSelect>>", lambda _e: self.onizle())
        b = ttk.Frame(sol); b.pack(fill="x", pady=(8, 0))
        ttk.Button(b, text="Seçilenleri yazdır", command=self.yazdir_secili).pack(side="left", padx=(0, 6))
        ttk.Button(b, text="Bekleyenlerin hepsini yazdır", command=self.yazdir_hepsi).pack(side="left", padx=(0, 6))
        ttk.Button(b, text="Listeden kaldır", command=self.kaldir).pack(side="left")
        self.oto = tk.BooleanVar(value=CFG["otomatik_yazdir"])
        ttk.Checkbutton(sol, text="Onay beklemeden otomatik yazdır", variable=self.oto, command=self.oto_kaydet).pack(anchor="w", pady=(8, 0))
        ttk.Label(sag, text="Etiket önizleme").pack()
        self.prev = tk.Label(sag, bg="white", width=32, height=11, relief="solid", bd=1); self.prev.pack(pady=4)

    def _alt(self):
        ttk = self.ttk
        f = ttk.Frame(self.r, padding=(14, 0, 14, 12)); f.pack(fill="x")
        ttk.Label(f, text="Yazıcı:").pack(side="left")
        self.yz = ttk.Combobox(f, state="readonly", width=30, values=["(Windows varsayılanı)"] + yazicilar()); self.yz.pack(side="left", padx=6)
        self.yz.set(CFG["printer"] or "(Windows varsayılanı)"); self.yz.bind("<<ComboboxSelected>>", lambda _e: self.yazici_kaydet())
        ttk.Button(f, text="Masaüstüne kısayol ekle", command=lambda: self.kisayol_yap("Desktop")).pack(side="right")
        ttk.Button(f, text="Windows açılışında başlat", command=lambda: self.kisayol_yap("Startup")).pack(side="right", padx=6)

    # ---- ayarlar ----
    def kopyala(self): self.r.clipboard_clear(); self.r.clipboard_append(self.adres)
    def sifre_kaydet(self):
        v = self.sifre.get().strip()
        if v and v != CFG["token"]: CFG["token"] = v; cfg_kaydet()
    def alt_kaydet(self): CFG["alt_yazi"] = self.alt.get().strip(); cfg_kaydet(); self.onizle()
    def oto_kaydet(self): CFG["otomatik_yazdir"] = bool(self.oto.get()); cfg_kaydet()
    def yazici_kaydet(self):
        v = self.yz.get(); CFG["printer"] = "" if v.startswith("(") else v; cfg_kaydet()
    def kisayol_yap(self, klasor):
        try:
            kisayol(klasor); self.mb.showinfo("Hızlı Fiyat", "Masaüstüne kısayol eklendi." if klasor == "Desktop" else "Windows açılışında otomatik başlayacak.")
        except Exception as e: self.mb.showerror("Hızlı Fiyat", str(e))

    # ---- dosya ----
    def dosya_sec(self):
        y = self.fd.askopenfilename(title="Wolvox'tan aldığınız Excel dosyası", filetypes=[("Excel / CSV", "*.xls *.xlsx *.csv"), ("Tümü", "*.*")])
        if y: CFG["dosya"] = y; cfg_kaydet(); self.dosya_yukle()
    def dosya_yukle(self, ilk=False):
        y = CFG["dosya"]
        if not y or not os.path.exists(y):
            self.yol_l.config(text="Dosya seçilmedi" if not y else "Dosya bulunamadı: " + y)
            if not ilk or y: self.durum_l.config(text="")
            return
        self.yol_l.config(text=y)
        try: yukle(y); self.durum_l.config(text=VERI["rapor"] or "")
        except Exception as e:
            self.durum_l.config(text="Dosya okunamadı: " + str(e)); VERI["mt"] = os.path.getmtime(y)
        self.uyari_l.config(text=VERI["uyari"])
        for k, x in self.cb.items():
            x["values"] = VERI["bas"]; x.set(CFG["sutun"].get(k, ""))
    def kontrol(self):
        q = self.kt.get().strip()
        if not q: return
        with KILIT:
            p = VERI["u"].get(q)
            bul = [p] if p else [u for u in VERI["u"].values() if tr(q) in tr(u["ad"])][:4]
        if not bul: self.kon_l.config(text="Listede yok: " + q + "  (Excel dosyasında bu barkod/ad bulunamadı)"); return
        self.kon_l.config(text="\n".join(f"{u['ad']}  ·  {u['barkod']}  ·  {fiyat_yaz(u['fiyat'])} TL" + ("   ⚠ fiyat 0" if u["fiyat"] == 0 else "") for u in bul))
    def sutun_sec(self, k):
        CFG["sutun"][k] = self.cb[k].get(); cfg_kaydet(); self.dosya_yukle()

    # ---- istekler ----
    def ekle(self, ist):
        iid = self.tv.insert("", 0, values=(ist["saat"], ist["ad"], ist["barkod"], fiyat_yaz(ist["fiyat"]) + " TL", ist["adet"], ist["durum"]), tags=("bekle",))
        self.istek[iid] = ist
    def goster(self, iid):
        ist = self.istek[iid]; v = list(self.tv.item(iid, "values")); v[5] = ist["durum"]
        etiket = "tamam" if ist["durum"] == "Yazdırıldı" else ("hata" if ist["durum"].startswith("Hata") else "bekle")
        self.tv.item(iid, values=v, tags=(etiket,))
    def bekleyen_say(self):
        self.bekleyen = sum(1 for i in self.istek.values() if i["durum"] == "Onay bekliyor")
        self.r.title(f"({self.bekleyen}) Hızlı Fiyat" if self.bekleyen else "Hızlı Fiyat")
    def onizle(self):
        s = self.tv.selection()
        if not s: self.prev.config(image="", text=""); return
        ist = self.istek[s[0]]
        with KILIT: u = VERI["u"].get(ist["barkod"]) or {"barkod": ist["barkod"], "ad": ist["ad"], "fiyat": ist["fiyat"]}
        self.onizleme = self.ImageTk.PhotoImage(etiket_ciz(u).resize((232, 160)))
        self.prev.config(image=self.onizleme, width=232, height=160)
    def bas(self, iid):
        ist = self.istek[iid]
        if ist["durum"] == "Yazdırıldı": return True
        try: istegi_bas(ist); ok = True
        except Exception as e: ist["durum"] = "Hata"; self.mb.showerror("Yazdırılamadı", f"{ist['ad']}\n\n{e}"); ok = False
        self.goster(iid); return ok
    def yazdir_secili(self):
        s = self.tv.selection()
        if not s: self.mb.showinfo("Hızlı Fiyat", "Önce listeden istek seçin."); return
        for iid in s:
            if not self.bas(iid): break
        self.bekleyen_say()
    def yazdir_hepsi(self):
        for iid, ist in list(self.istek.items()):
            if ist["durum"] == "Onay bekliyor" and not self.bas(iid): break
        self.bekleyen_say()
    def kaldir(self):
        for iid in self.tv.selection(): self.tv.delete(iid); self.istek.pop(iid, None)
        self.bekleyen_say()

    def one_getir(self):
        try:
            self.r.deiconify(); self.r.lift(); self.r.attributes("-topmost", True); self.r.after(900, lambda: self.r.attributes("-topmost", False)); self.r.bell()
        except Exception: pass
    def dongu(self):
        while True:
            try: self.sonuc.get_nowait()()
            except queue.Empty: break
        yeni = False
        while True:
            try: ist = GELEN.get_nowait()
            except queue.Empty: break
            self.ekle(ist); yeni = True
            if CFG["otomatik_yazdir"]: self.bas(self.tv.get_children()[0])
        if yeni:
            self.bekleyen_say()
            if self.bekleyen: self.one_getir()
        self.tick += 1
        if self.tick % 4 == 0 and CFG.get("kaynak") == "excel" and CFG["dosya"] and os.path.exists(CFG["dosya"]):
            try:
                if os.path.getmtime(CFG["dosya"]) != VERI["mt"]: self.dosya_yukle()
            except OSError: pass
        self.r.after(700, self.dongu)
    def kapat(self):
        if self.mb.askyesno("Hızlı Fiyat", "Kapatırsanız telefon bağlanamaz ve yazdırma istekleri gelmez.\nKapatılsın mı?"): self.r.destroy()

def main():
    cfg_yukle()
    if "--deneme" in sys.argv:
        etiket_ciz({"barkod": "8680508952371", "ad": "SEHER SPORCU ATLET", "fiyat": 100.0}).save(os.path.join(BASE, "deneme.png")); return
    try: sunucu_baslat()
    except OSError as e:
        import tkinter, tkinter.messagebox as mb
        tkinter.Tk().withdraw(); mb.showerror("Hızlı Fiyat", f"Port {CFG['port']} kullanılamıyor. Uygulama zaten açık olabilir.\n\n{e}"); return
    Uygulama().r.mainloop()
if __name__ == "__main__": main()

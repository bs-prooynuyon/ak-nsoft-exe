# Hızlı Fiyat - bilgisayar ara programı
# Telefondan gelen "yazdır" isteğini alır, 58x40 etiketi çizer, Argox'a gönderir.
# Wolvox'un veritabanına dokunmaz. Ürün listesi urunler.csv dosyasından okunur.
import csv, io, json, os, socket, sys, time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs
from PIL import Image, ImageDraw, ImageFont

BASE = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
CFG = {"port": 8765, "token": "degistir", "printer": "", "csv": "urunler.csv",
       "dry_run": False, "varsayilan_aciklama": ""}
try:
    CFG.update(json.load(open(os.path.join(BASE, "config.json"), encoding="utf-8")))
except FileNotFoundError:
    pass

K = 203 / 96          # 96 dpi tasarım ölçüsü -> 203 dpi yazıcı noktası
def px(v): return round(v * K)
W, H = 464, 320       # 58x40 mm @203dpi

def font(bold, size):
    adlar = (["tahomabd.ttf", "arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"] if bold
             else ["tahoma.ttf", "arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"])
    for a in adlar:
        try: return ImageFont.truetype(a, size)
        except OSError: pass
    return ImageFont.load_default()

def fiyat_yaz(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

L = ["0001101","0011001","0010011","0111101","0100011","0110001","0101111","0111011","0110111","0001011"]
R = [s.translate(str.maketrans("01", "10")) for s in L]
G = [s[::-1] for s in R]
PAR = ["LLLLLL","LLGLGG","LLGGLG","LLGGGL","LGLLGG","LGGLLG","LGGGLL","LGLGLG","LGLGGL","LGGLGL"]
def ean13_bits(kod):
    if not (len(kod) == 13 and kod.isdigit()): return None
    p = PAR[int(kod[0])]; b = "101"
    for i in range(6): b += (L if p[i] == "L" else G)[int(kod[i + 1])]
    b += "01010"
    for i in range(7, 13): b += R[int(kod[i])]
    return b + "101"

def sigdir(d, text, f_bold, boyut, maks, min_boyut=10):
    while boyut > min_boyut and d.textlength(text, font=font(f_bold, boyut)) > maks: boyut -= 1
    return font(f_bold, boyut)

def etiket_ciz(u):
    img = Image.new("L", (W, H), 255); d = ImageDraw.Draw(img)
    d.text((px(8), px(8)), u["ad"], font=sigdir(d, u["ad"], True, px(12), px(202)), fill=0)
    f = font(True, px(35)); fy = fiyat_yaz(u["fiyat"])
    d.text((px(15), px(25)), fy, font=f, fill=0)
    d.text((px(15) + d.textlength(fy, font=f) + px(3), px(27)), "TL", font=font(True, px(21)), fill=0)
    ac = u.get("aciklama") or CFG["varsayilan_aciklama"]
    if ac: d.text((px(16), px(68)), ac, font=sigdir(d, ac, False, px(16), px(202)), fill=0)
    bits = ean13_bits(u["barkod"]); m = 3; y = px(94); bh = px(26)
    if bits:
        x0 = px(8) + (px(180) - len(bits) * m) // 2
        for i, c in enumerate(bits):
            if c == "1": d.rectangle((x0 + i * m, y, x0 + i * m + m - 1, y + bh), fill=0)
    no = f"{u['barkod'][0]} {u['barkod'][1:]}" if bits else u["barkod"]
    fn = font(True, px(15)); tw = d.textlength(no, font=fn)
    d.text((px(8) + (px(180) - tw) / 2, y + bh + 4), no, font=fn, fill=0)
    return img

# ---- ürün listesi (CSV) ----
_cache = {"mt": 0, "veri": {}}
ADLAR = {"barkod": ["barkod", "barkodu"], "ad": ["stok_adi", "stok adi", "stok adı", "adi", "adı", "ad", "urun", "ürün"],
         "fiyat": ["fiyat", "ksf1", "satis fiyati", "satış fiyatı"], "aciklama": ["aciklama", "açıklama"]}
def sayi(s):
    s = str(s).strip().replace("TL", "").replace(" ", "")
    if "," in s: s = s.replace(".", "").replace(",", ".")
    return float(s or 0)
def urunler():
    yol = CFG["csv"] if os.path.isabs(CFG["csv"]) else os.path.join(BASE, CFG["csv"])
    if not os.path.exists(yol): return {}
    mt = os.path.getmtime(yol)
    if mt != _cache["mt"]:
        ham = open(yol, "rb").read()
        try: metin = ham.decode("utf-8-sig")
        except UnicodeDecodeError: metin = ham.decode("cp1254")
        ayr = ";" if metin.split("\n")[0].count(";") >= metin.split("\n")[0].count(",") else ","
        satirlar = list(csv.DictReader(io.StringIO(metin), delimiter=ayr))
        veri = {}
        for r in satirlar:
            r = {k.strip().lower(): (v or "").strip() for k, v in r.items() if k}
            u = {}
            for alan, adaylar in ADLAR.items():
                u[alan] = next((r[a] for a in adaylar if a in r), "")
            if not u["barkod"]: continue
            try: u["fiyat"] = sayi(u["fiyat"])
            except ValueError: u["fiyat"] = 0.0
            veri[u["barkod"]] = u
        zenginlestir(veri)
        _cache.update(mt=mt, veri=veri)
    return _cache["veri"]

# ---- fiyat değişimi ve "etiket basıldı" takibi (state.json) ----
STATE = os.path.join(BASE, "state.json")
def durum_yukle():
    try: return json.load(open(STATE, encoding="utf-8"))
    except (FileNotFoundError, ValueError): return {}
def durum_kaydet(s):
    json.dump(s, open(STATE, "w", encoding="utf-8"), ensure_ascii=False)
def zenginlestir(veri):
    s = durum_yukle(); ilk = not s; now = time.time()
    for b, u in veri.items():
        k = s.get(b)
        if k is None:
            k = s[b] = {"fiyat": u["fiyat"], "eski": u["fiyat"], "tarih": 0 if ilk else now, "basildi": ilk}
        elif abs(k["fiyat"] - u["fiyat"]) > 0.001:
            k.update(eski=k["fiyat"], fiyat=u["fiyat"], tarih=now, basildi=False)
        u["eski"] = k["eski"]; u["basildi"] = k["basildi"]
        u["gun"] = 999 if k["tarih"] == 0 else int((now - k["tarih"]) // 86400)
    durum_kaydet(s)
def isaretle_basildi(b):
    s = durum_yukle()
    if b in s: s[b]["basildi"] = True; durum_kaydet(s)
    if b in _cache["veri"]: _cache["veri"][b]["basildi"] = True

# ---- yazdırma ----
def yazdir(imgler):
    if CFG["dry_run"]:
        os.makedirs(os.path.join(BASE, "cikti"), exist_ok=True)
        for i, im in enumerate(imgler):
            im.save(os.path.join(BASE, "cikti", f"etiket_{int(time.time())}_{i}.png"))
        return "deneme: cikti klasorune kaydedildi"
    import win32print, win32ui
    from PIL import ImageWin
    ad = CFG["printer"] or win32print.GetDefaultPrinter()
    dc = win32ui.CreateDC(); dc.CreatePrinterDC(ad); dc.StartDoc("Hizli Fiyat Etiket")
    w, h = dc.GetDeviceCaps(8), dc.GetDeviceCaps(10)
    for im in imgler:
        dc.StartPage(); ImageWin.Dib(im.convert("RGB")).draw(dc.GetHandleOutput(), (0, 0, w, h)); dc.EndPage()
    dc.EndDoc(); dc.DeleteDC()
    return ad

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
        if u.path == "/durum": return self._cevap(200, {"ok": True, "urun_sayisi": len(urunler()), "deneme": CFG["dry_run"]})
        if u.path == "/urunler": return self._cevap(200, list(urunler().values()))
        if u.path == "/onizle":
            p = urunler().get((q.get("barkod") or [""])[0])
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
            p = urunler().get(str(g.get("barkod", "")))
            if not p: return self._cevap(404, {"hata": "Ürün listede yok: " + str(g.get("barkod", ""))})
            yazdir([etiket_ciz(p)] * adet)
            isaretle_basildi(p["barkod"])
            self._cevap(200, {"ok": True, "adet": adet, "urun": p["ad"]})
        except Exception as e:
            self._cevap(500, {"hata": str(e)})

def ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try: s.connect(("8.8.8.8", 80)); return s.getsockname()[0]
    except OSError: return "127.0.0.1"
    finally: s.close()

if __name__ == "__main__":
    if "--yazicilar" in sys.argv:
        import win32print
        for p in win32print.EnumPrinters(2): print(p[2])
        sys.exit()
    if "--deneme" in sys.argv:
        ornek = {"barkod": "8680508952371", "ad": "SEHER SPORCU ATLET", "fiyat": 100.0, "aciklama": "ŞİRİN BEBE VE İÇ GİYİM"}
        etiket_ciz(ornek).save(os.path.join(BASE, "deneme.png")); print("deneme.png yazıldı"); sys.exit()
    print(f"Hızlı Fiyat ara programı çalışıyor.\nTelefona şu adresi yazın:  http://{ip()}:{CFG['port']}\nÜrün sayısı: {len(urunler())}")
    ThreadingHTTPServer(("0.0.0.0", CFG["port"]), Isleyici).serve_forever()

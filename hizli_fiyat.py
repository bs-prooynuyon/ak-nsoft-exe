# Hızlı Fiyat - masaüstü uygulaması (Akınsoft Wolvox Firebird Entegrasyon - Manuel Yenileme)
import io, json, os, queue, re, socket, subprocess, sys, threading, time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs
from PIL import Image, ImageDraw, ImageFont

FROZEN = getattr(sys, "frozen", False)
BASE = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
RES = getattr(sys, "_MEIPASS", BASE)
CFGYOL = os.path.join(BASE, "config.json")

CFG = {
    "port": 8765,
    "token": "degistir",
    "printer": "",
    "fb_host": "127.0.0.1",
    "fb_port": 3050,
    "fb_yol": r"D:\AKINSOFT\Wolvox8\Database_FB\100\2020\WOLVOX.FDB",
    "fb_user": "SYSDBA",
    "fb_pass": "masterkey",
    "otomatik_yazdir": False,
    "alt_yazi": "ŞİRİN BEBE VE İÇ GİYİM",
    "dry_run": False,
}

def cfg_yukle():
    try:
        CFG.update(json.load(open(CFGYOL, encoding="utf-8")))
    except (FileNotFoundError, ValueError):
        pass

def cfg_kaydet():
    json.dump(CFG, open(CFGYOL, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

# ================= Etiket çizimi (58x40 mm, 203 dpi) =================
K = 203 / 96
def px(v): return round(v * K)
W, H = 464, 320

def font(bold, size):
    adlar = (
        ["tahomabd.ttf", "arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"]
        if bold
        else ["tahoma.ttf", "arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"]
    )
    for a in adlar:
        try:
            return ImageFont.truetype(a, size)
        except OSError:
            pass
    return ImageFont.load_default()

def fiyat_yaz(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

L = ["0001101","0011001","0010011","0111101","0100011","0110001","0101111","0111011","0110111","0001011"]
R = [s.translate(str.maketrans("01", "10")) for s in L]
G = [s[::-1] for s in R]
PAR = ["LLLLLL","LLGLGG","LLGGLG","LLGGGL","LGLLGG","LGGLLG","LGGGLL","LGLGLG","LGLGGL","LGGLGL"]

def ean13_bits(kod):
    if len(kod) == 12 and kod.isdigit():
        kod = "0" + kod
    if not (len(kod) == 13 and kod.isdigit()):
        return None
    p = PAR[int(kod[0])]
    b = "101"
    for i in range(6):
        b += (L if p[i] == "L" else G)[int(kod[i + 1])]
    b += "01010"
    for i in range(7, 13):
        b += R[int(kod[i])]
    return b + "101"

def sigdir(d, text, bold, boyut, maks, min_boyut=10):
    while boyut > min_boyut and d.textlength(text, font=font(bold, boyut)) > maks:
        boyut -= 1
    return font(bold, boyut)

def etiket_ciz(u):
    img = Image.new("L", (W, H), 255)
    d = ImageDraw.Draw(img)
    d.text((px(8), px(8)), u["ad"], font=sigdir(d, u["ad"], True, px(12), px(202)), fill=0)
    f = font(True, px(35))
    fy = fiyat_yaz(u["fiyat"])
    d.text((px(15), px(25)), fy, font=f, fill=0)
    d.text((px(15) + d.textlength(fy, font=f) + px(3), px(27)), "TL", font=font(True, px(21)), fill=0)
    ac = CFG.get("alt_yazi", "")
    if ac:
        d.text((px(16), px(68)), ac, font=sigdir(d, ac, False, px(16), px(202)), fill=0)
    bits = ean13_bits(u["barkod"])
    m = 3
    y = px(94)
    bh = px(26)
    if bits:
        x0 = px(8) + (px(180) - len(bits) * m) // 2
        for i, c in enumerate(bits):
            if c == "1":
                d.rectangle((x0 + i * m, y, x0 + i * m + m - 1, y + bh), fill=0)
    b = u["barkod"]
    no = f"{b[0]} {b[1:]}" if bits and len(b) == 13 else b
    fn = font(True, px(15))
    tw = d.textlength(no, font=fn)
    d.text((px(8) + (px(180) - tw) / 2, y + bh + 4), no, font=fn, fill=0)
    return img

# ================= Akınsoft Wolvox Firebird Bağlantısı =================
VERI = {"u": {}, "uyari": "", "rapor": "", "son_guncelleme": ""}
KILIT = threading.RLock()

def metin(v):
    if v is None:
        return ""
    if isinstance(v, bytes):
        for enc in ("cp1254", "utf-8", "latin1"):
            try:
                return v.decode(enc).strip()
            except UnicodeDecodeError:
                pass
    return str(v).strip()

def sayi(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("TL", "").replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s or 0)
    except ValueError:
        return 0.0

STATE = os.path.join(BASE, "state.json")
def durum_yukle():
    try:
        return json.load(open(STATE, encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        return {}

def durum_kaydet(s):
    json.dump(s, open(STATE, "w", encoding="utf-8"), ensure_ascii=False)

def zenginlestir(veri):
    s = durum_yukle()
    if s.get("_kaynak") != "firebird":
        s = {"_kaynak": "firebird", "u": {}}
    st = s.setdefault("u", {})
    ilk = not st
    now = time.time()
    for b, u in veri.items():
        k = st.get(b)
        if k is None:
            k = st[b] = {"fiyat": u["fiyat"], "eski": u["fiyat"], "tarih": 0 if ilk else now, "basildi": ilk}
        elif abs(k["fiyat"] - u["fiyat"]) > 0.001:
            k.update(eski=k["fiyat"], fiyat=u["fiyat"], tarih=now, basildi=False)
        u["eski"] = k["eski"]
        u["basildi"] = k["basildi"]
        u["gun"] = 999 if k["tarih"] == 0 else int((now - k["tarih"]) // 86400)
    durum_kaydet(s)

def isaretle_basildi(b):
    s = durum_yukle()
    st = s.get("u", {})
    if b in st:
        st[b]["basildi"] = True
        durum_kaydet(s)
    with KILIT:
        if b in VERI["u"]:
            VERI["u"][b]["basildi"] = True

def firebird_baglan():
    import firebirdsql
    return firebirdsql.connect(
        host=CFG.get("fb_host", "127.0.0.1"),
        port=int(CFG.get("fb_port", 3050)),
        database=CFG.get("fb_yol", ""),
        user=CFG.get("fb_user", "SYSDBA"),
        password=CFG.get("fb_pass", "masterkey"),
        charset="WIN1254",
    )

def wolvox_oku():
    yol = CFG.get("fb_yol", "").strip()
    if not yol:
        raise ValueError("Veritabanı yolu belirtilmemiş.")
    if CFG.get("fb_host", "127.0.0.1") in ("127.0.0.1", "localhost") and not os.path.exists(yol):
        raise FileNotFoundError(f"Veritabanı dosyası bulunamadı: {yol}")

    conn = firebird_baglan()
    cur = conn.cursor()
    try:
        cur.execute("""
            SELECT TRIM(RDB$FIELD_NAME)
            FROM RDB$RELATION_FIELDS
            WHERE RDB$RELATION_NAME = 'STOK'
        """)
        kolonlar = {metin(r[0]).upper() for r in cur.fetchall()}
        if not kolonlar:
            raise ValueError("WOLVOX.FDB içinde STOK tablosu bulunamadı.")

        fiyat_kolonu = next(
            (k for k in ("SATIS_FIYATI1", "SATIS_FIYATI", "KSF1", "PERAKENDE_FIYATI") if k in kolonlar),
            None,
        )
        if not fiyat_kolonu:
            raise ValueError("STOK tablosunda satış fiyatı sütunu (SATIS_FIYATI1) bulunamadı.")

        aktif_filtre = "WHERE COALESCE(AKTIF, 1) = 1" if "AKTIF" in kolonlar else ""
        has_blkodu = "BLKODU" in kolonlar

        sorgu = f"SELECT {'BLKODU,' if has_blkodu else ''} BARKODU, STOK_ADI, {fiyat_kolonu} FROM STOK {aktif_filtre}"
        cur.execute(sorgu)

        veri = {}
        blk_map = {}
        bos = tekrar = sifir = 0

        for row in cur.fetchall():
            if has_blkodu:
                blk, b_raw, ad_raw, f_raw = row
            else:
                blk, (b_raw, ad_raw, f_raw) = None, row

            b = metin(b_raw)
            ad = metin(ad_raw)
            f = sayi(f_raw)

            if blk is not None:
                blk_map[blk] = (ad, f)

            if not b:
                bos += 1
                continue
            if b in veri:
                tekrar += 1
                continue
            if f == 0:
                sifir += 1
            veri[b] = {"barkod": b, "ad": ad, "fiyat": f, "aciklama": CFG.get("alt_yazi", "")}

        cur.execute("SELECT 1 FROM RDB$RELATIONS WHERE RDB$RELATION_NAME = 'STOK_BARKOD'")
        if cur.fetchone() and has_blkodu:
            try:
                cur.execute("SELECT BLSTKODU, BARKODU FROM STOK_BARKOD")
                for blst, ek_b_raw in cur.fetchall():
                    ek_b = metin(ek_b_raw)
                    if ek_b and ek_b not in veri and blst in blk_map:
                        ad, f = blk_map[blst]
                        veri[ek_b] = {"barkod": ek_b, "ad": ad, "fiyat": f, "aciklama": CFG.get("alt_yazi", "")}
            except Exception:
                pass

        zenginlestir(veri)
        ek = []
        if bos: ek.append(f"{bos} barkodsuz ürün atlandı")
        if sifir: ek.append(f"{sifir} ürünün fiyatı 0")
        saat = time.strftime("%H:%M:%S")
        with KILIT:
            VERI.update(
                u=veri,
                uyari="",
                son_guncelleme=saat,
                rapor=f"Wolvox: {len(veri)} barkod yüklendi (Son yenileme: {saat})"
                      + (" · " + ", ".join(ek) if ek else ""),
            )
    finally:
        cur.close()
        conn.close()

def barkodlari_ayir(ham):
    """Tek barkod içinde 4-5 birleşik barkod varsa hepsini ayrıştırır."""
    ham = str(ham or "").strip()
    if not ham:
        return []
    parcalar = [p.strip() for p in re.split(r"[|\-,;/\s\r\n]+", ham) if p.strip()]
    sonuc = []
    for p in parcalar:
        if p.isdigit() and len(p) >= 26 and len(p) % 13 == 0:
            sonuc.extend([p[i:i+13] for i in range(0, len(p), 13)])
        else:
            sonuc.append(p)
    return sonuc

# ================= Yazdırma =================
def yazicilar():
    try:
        import win32print
        return [p[2] for p in win32print.EnumPrinters(2)]
    except Exception:
        return []

def yazdir(imgler):
    if CFG.get("dry_run"):
        os.makedirs(os.path.join(BASE, "cikti"), exist_ok=True)
        for i, im in enumerate(imgler):
            im.save(os.path.join(BASE, "cikti", f"etiket_{int(time.time())}_{i}.png"))
        return
    import win32print, win32ui
    from PIL import ImageWin
    ad = CFG["printer"] or win32print.GetDefaultPrinter()
    dc = win32ui.CreateDC()
    dc.CreatePrinterDC(ad)
    dc.StartDoc("Hizli Fiyat Etiket")
    w, h = dc.GetDeviceCaps(8), dc.GetDeviceCaps(10)
    for im in imgler:
        dc.StartPage()
        ImageWin.Dib(im.convert("RGB")).draw(dc.GetHandleOutput(), (0, 0, w, h))
        dc.EndPage()
    dc.EndDoc()
    dc.DeleteDC()

def istegi_bas(ist):
    with KILIT:
        u = VERI["u"].get(ist["barkod"])
    u = u or {"barkod": ist["barkod"], "ad": ist["ad"], "fiyat": ist["fiyat"]}
    yazdir([etiket_ciz(u)] * ist["adet"])
    isaretle_basildi(ist["barkod"])
    ist["durum"] = "Yazdırıldı"

# ================= Telefon sunucusu =================
GELEN = queue.Queue()
_id = [0]

class Isleyici(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _cevap(self, kod, govde, tur="application/json"):
        if not isinstance(govde, bytes):
            govde = json.dumps(govde, ensure_ascii=False).encode("utf-8")
        self.send_response(kod)
        self.send_header("Content-Type", tur + ("; charset=utf-8" if "json" in tur else ""))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "X-Token, Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Content-Length", str(len(govde)))
        self.end_headers()
        self.wfile.write(govde)

    def do_OPTIONS(self):
        self._cevap(204, b"")

    def _yetki(self, q):
        t = self.headers.get("X-Token") or (q.get("token") or [""])[0]
        if t != CFG["token"]:
            self._cevap(401, {"hata": "Şifre yanlış"})
            return False
        return True

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        if not self._yetki(q):
            return
        with KILIT:
            veri_dict = dict(VERI["u"])
        if u.path == "/durum":
            return self._cevap(200, {"ok": True, "urun_sayisi": len(veri_dict), "son_guncelleme": VERI["son_guncelleme"]})
        if u.path == "/urunler":
            return self._cevap(200, list(veri_dict.values()))
        if u.path == "/coz":
            ham = (q.get("barkod") or [""])[0]
            kodlar = barkodlari_ayir(ham)
            bulunan = [veri_dict[k] for k in kodlar if k in veri_dict]
            bulunamayan = [k for k in kodlar if k not in veri_dict]
            return self._cevap(200, {"ok": True, "bulunan": bulunan, "bulunamayan": bulunamayan})
        if u.path == "/onizle":
            p = veri_dict.get((q.get("barkod") or [""])[0])
            if not p:
                return self._cevap(404, {"hata": "Ürün bulunamadı"})
            b = io.BytesIO()
            etiket_ciz(p).save(b, "PNG")
            return self._cevap(200, b.getvalue(), "image/png")
        self._cevap(404, {"hata": "Yok"})

    def do_POST(self):
        u = urlparse(self.path)
        if not self._yetki({}):
            return
        if u.path != "/yazdir":
            return self._cevap(404, {"hata": "Yok"})
        try:
            g = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
            adet = max(1, min(500, int(g.get("adet", 1))))
            kodlar = barkodlari_ayir(str(g.get("barkod", "")))
            if not kodlar:
                return self._cevap(400, {"hata": "Barkod boş"})

            with KILIT:
                bulunanlar = [VERI["u"][k] for k in kodlar if k in VERI["u"]]

            if not bulunanlar:
                return self._cevap(404, {"hata": "Ürün listede yok: " + str(g.get("barkod", ""))})

            for p in bulunanlar:
                _id[0] += 1
                ist = {
                    "id": _id[0],
                    "saat": time.strftime("%H:%M:%S"),
                    "barkod": p["barkod"],
                    "ad": p["ad"],
                    "fiyat": p["fiyat"],
                    "adet": adet,
                    "durum": "Onay bekliyor",
                }
                GELEN.put(ist)

            self._cevap(
                200,
                {
                    "ok": True,
                    "adet": adet,
                    "urun": ", ".join(p["ad"] for p in bulunanlar),
                    "durum": "yazdirildi" if CFG["otomatik_yazdir"] else "bekliyor",
                },
            )
        except Exception as e:
            self._cevap(500, {"hata": str(e)})

def yerel_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"
    finally:
        s.close()

def sunucu_baslat():
    srv = ThreadingHTTPServer(("0.0.0.0", CFG["port"]), Isleyici)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv

# ================= Kısayollar =================
def kisayol(klasor, ad="Hızlı Fiyat"):
    if not FROZEN:
        raise RuntimeError("Kısayol sadece HizliFiyat.exe ile oluşturulabilir.")
    exe = sys.executable
    ps = (
        f'$d=[Environment]::GetFolderPath("{klasor}");$s=(New-Object -ComObject WScript.Shell).CreateShortcut("$d\\{ad}.lnk");'
        f'$s.TargetPath="{exe}";$s.WorkingDirectory="{BASE}";$s.IconLocation="{exe},0";$s.Save()'
    )
    r = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps],
        capture_output=True,
        text=True,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    if r.returncode != 0:
        raise RuntimeError(r.stderr.strip() or "Kısayol oluşturulamadı")

# ================= Pencere =================
class Uygulama:
    MAVI, ARKA, YAZI = "#2f5f94", "#eceef1", "#27303a"

    def __init__(self):
        import tkinter as tk
        from tkinter import ttk, filedialog, messagebox
        from PIL import ImageTk

        self.tk, self.ttk, self.fd, self.mb, self.ImageTk = tk, ttk, filedialog, messagebox, ImageTk
        r = self.r = tk.Tk()
        r.title("Hızlı Fiyat - Wolvox")
        r.geometry("920x700")
        r.minsize(840, 640)
        r.configure(bg=self.ARKA)
        try:
            self.ikon = tk.PhotoImage(file=os.path.join(RES, "assets", "ikon.png"))
            r.iconphoto(True, self.ikon)
        except Exception:
            pass
        st = ttk.Style(r)
        try:
            st.theme_use("vista" if os.name == "nt" else "clam")
        except Exception:
            pass
        st.configure("Treeview", rowheight=26, font=("Segoe UI", 10))
        st.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

        self.istek = {}
        self.bekleyen = 0
        self.onizleme = None

        self._ust()
        self._veritabani()
        self._istekler()
        self._alt()

        r.protocol("WM_DELETE_WINDOW", self.kapat)
        self.db_yenile()
        r.after(700, self.dongu)

    def _ust(self):
        tk, ttk = self.tk, self.ttk
        f = tk.Frame(self.r, bg=self.MAVI, padx=16, pady=12)
        f.pack(fill="x")
        tk.Label(f, text="Hızlı Fiyat (Wolvox)", bg=self.MAVI, fg="white", font=("Segoe UI", 18, "bold")).grid(row=0, column=0, sticky="w")
        self.adres = f"http://{yerel_ip()}:{CFG['port']}"
        tk.Label(f, text="Telefona bu adresi yazın:", bg=self.MAVI, fg="#dbe6f3", font=("Segoe UI", 10)).grid(row=0, column=1, padx=(30, 6), sticky="e")
        tk.Label(f, text=self.adres, bg=self.MAVI, fg="white", font=("Consolas", 13, "bold")).grid(row=0, column=2, sticky="w")
        ttk.Button(f, text="Kopyala", command=self.kopyala).grid(row=0, column=3, padx=8)

        tk.Label(f, text="Şifre:", bg=self.MAVI, fg="#dbe6f3", font=("Segoe UI", 10)).grid(row=1, column=1, sticky="e", padx=(30, 6), pady=(8, 0))
        self.sifre = tk.StringVar(value=CFG["token"])
        e = ttk.Entry(f, textvariable=self.sifre, width=22)
        e.grid(row=1, column=2, sticky="w", pady=(8, 0))
        e.bind("<FocusOut>", lambda _e: self.sifre_kaydet())
        e.bind("<Return>", lambda _e: self.sifre_kaydet())
        f.columnconfigure(1, weight=1)

    def _veritabani(self):
        tk, ttk = self.tk, self.ttk
        f = ttk.LabelFrame(self.r, text=" Akınsoft Wolvox Firebird Veritabanı ", padding=10)
        f.pack(fill="x", padx=14, pady=(12, 0))

        self.yol_l = ttk.Label(f, text=CFG["fb_yol"], wraplength=580)
        self.yol_l.grid(row=0, column=0, sticky="w")

        b = ttk.Frame(f)
        b.grid(row=0, column=1, sticky="e")
        ttk.Button(b, text="WOLVOX.FDB seç…", command=self.db_sec).pack(side="left", padx=4)
        self.btn_yenile = ttk.Button(b, text="Yenile", command=self.db_yenile)
        self.btn_yenile.pack(side="left")
        f.columnconfigure(0, weight=1)

        self.durum_l = ttk.Label(f, text="Bağlanıyor...", font=("Segoe UI", 10, "bold"), foreground="#2f5f94")
        self.durum_l.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))

        self.uyari_l = tk.Label(f, text="", fg="#c0392b", wraplength=840, justify="left", font=("Segoe UI", 10, "bold"))
        self.uyari_l.grid(row=2, column=0, columnspan=2, sticky="w")

        a = ttk.Frame(f)
        a.grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(a, text="Etiket alt yazısı:").pack(side="left")
        self.alt = tk.StringVar(value=CFG["alt_yazi"])
        e = ttk.Entry(a, textvariable=self.alt, width=34)
        e.pack(side="left", padx=6)
        e.bind("<FocusOut>", lambda _e: self.alt_kaydet())
        e.bind("<Return>", lambda _e: self.alt_kaydet())

    def _istekler(self):
        tk, ttk = self.tk, self.ttk
        f = ttk.LabelFrame(self.r, text=" Telefondan gelen yazdırma istekleri ", padding=10)
        f.pack(fill="both", expand=True, padx=14, pady=12)
        sag = ttk.Frame(f)
        sag.pack(side="right", padx=(12, 0), anchor="n")
        sol = ttk.Frame(f)
        sol.pack(side="left", fill="both", expand=True)

        cols = ("saat", "urun", "barkod", "fiyat", "adet", "durum")
        self.tv = ttk.Treeview(sol, columns=cols, show="headings", selectmode="extended", height=8)
        for c, t, w in (("saat", "Saat", 65), ("urun", "Ürün", 170), ("barkod", "Barkod", 115), ("fiyat", "Fiyat", 75), ("adet", "Adet", 45), ("durum", "Durum", 105)):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor="w")
        self.tv.tag_configure("bekle", background="#fff4cf")
        self.tv.tag_configure("tamam", foreground="#3d7a57")
        self.tv.tag_configure("hata", foreground="#c0392b")
        self.tv.pack(fill="both", expand=True)
        self.tv.bind("<<TreeviewSelect>>", lambda _e: self.onizle())

        b = ttk.Frame(sol)
        b.pack(fill="x", pady=(8, 0))
        ttk.Button(b, text="Seçilenleri yazdır", command=self.yazdir_secili).pack(side="left", padx=(0, 6))
        ttk.Button(b, text="Bekleyenlerin hepsini yazdır", command=self.yazdir_hepsi).pack(side="left", padx=(0, 6))
        ttk.Button(b, text="Listeden kaldır", command=self.kaldir).pack(side="left")

        self.oto = tk.BooleanVar(value=CFG["otomatik_yazdir"])
        ttk.Checkbutton(sol, text="Onay beklemeden otomatik yazdır", variable=self.oto, command=self.oto_kaydet).pack(anchor="w", pady=(8, 0))

        ttk.Label(sag, text="Etiket önizleme").pack()
        self.prev = tk.Label(sag, bg="white", width=32, height=11, relief="solid", bd=1)
        self.prev.pack(pady=4)

    def _alt(self):
        ttk = self.ttk
        f = ttk.Frame(self.r, padding=(14, 0, 14, 12))
        f.pack(fill="x")
        ttk.Label(f, text="Yazıcı:").pack(side="left")
        self.yz = ttk.Combobox(f, state="readonly", width=30, values=["(Windows varsayılanı)"] + yazicilar())
        self.yz.pack(side="left", padx=6)
        self.yz.set(CFG["printer"] or "(Windows varsayılanı)")
        self.yz.bind("<<ComboboxSelected>>", lambda _e: self.yazici_kaydet())
        ttk.Button(f, text="Masaüstüne kısayol ekle", command=lambda: self.kisayol_yap("Desktop")).pack(side="right")
        ttk.Button(f, text="Windows açılışında başlat", command=lambda: self.kisayol_yap("Startup")).pack(side="right", padx=6)

    # ---- ayarlar ----
    def kopyala(self):
        self.r.clipboard_clear()
        self.r.clipboard_append(self.adres)

    def sifre_kaydet(self):
        v = self.sifre.get().strip()
        if v and v != CFG["token"]:
            CFG["token"] = v
            cfg_kaydet()

    def alt_kaydet(self):
        CFG["alt_yazi"] = self.alt.get().strip()
        cfg_kaydet()
        self.onizle()

    def oto_kaydet(self):
        CFG["otomatik_yazdir"] = bool(self.oto.get())
        cfg_kaydet()

    def yazici_kaydet(self):
        v = self.yz.get()
        CFG["printer"] = "" if v.startswith("(") else v
        cfg_kaydet()

    def kisayol_yap(self, klasor):
        try:
            kisayol(klasor)
            self.mb.showinfo("Hızlı Fiyat", "Masaüstüne kısayol eklendi." if klasor == "Desktop" else "Windows açılışında otomatik başlayacak.")
        except Exception as e:
            self.mb.showerror("Hızlı Fiyat", str(e))

    # ---- veritabanı ----
    def db_sec(self):
        y = self.fd.askopenfilename(title="Akınsoft WOLVOX.FDB dosyasını seçin", filetypes=[("Firebird Veritabanı", "*.fdb *.FDB"), ("Tümü", "*.*")])
        if y:
            CFG["fb_yol"] = y.replace("/", "\\")
            cfg_kaydet()
            self.yol_l.config(text=CFG["fb_yol"])
            self.db_yenile()

    def db_yenile(self):
        self.btn_yenile.config(state="disabled")
        self.durum_l.config(text="Wolvox veritabanından yenileniyor...", foreground="#2f5f94")
        def islem():
            try:
                wolvox_oku()
                self.r.after(0, lambda: self.durum_l.config(text=VERI["rapor"], foreground="#3d7a57"))
                self.r.after(0, lambda: self.uyari_l.config(text=""))
            except Exception as e:
                hata = f"Veritabanı bağlantı hatası: {e}"
                self.r.after(0, lambda: self.durum_l.config(text="Bağlantı başarısız", foreground="#c0392b"))
                self.r.after(0, lambda: self.uyari_l.config(text=hata))
            finally:
                self.r.after(0, lambda: self.btn_yenile.config(state="normal"))
        threading.Thread(target=islem, daemon=True).start()

    # ---- istekler ----
    def ekle(self, ist):
        iid = self.tv.insert("", 0, values=(ist["saat"], ist["ad"], ist["barkod"], fiyat_yaz(ist["fiyat"]) + " TL", ist["adet"], ist["durum"]), tags=("bekle",))
        self.istek[iid] = ist

    def goster(self, iid):
        ist = self.istek[iid]
        v = list(self.tv.item(iid, "values"))
        v[5] = ist["durum"]
        etiket = "tamam" if ist["durum"] == "Yazdırıldı" else ("hata" if ist["durum"].startswith("Hata") else "bekle")
        self.tv.item(iid, values=v, tags=(etiket,))

    def bekleyen_say(self):
        self.bekleyen = sum(1 for i in self.istek.values() if i["durum"] == "Onay bekliyor")
        self.r.title(f"({self.bekleyen}) Hızlı Fiyat - Wolvox" if self.bekleyen else "Hızlı Fiyat - Wolvox")

    def onizle(self):
        s = self.tv.selection()
        if not s:
            self.prev.config(image="", text="")
            return
        ist = self.istek[s[0]]
        with KILIT:
            u = VERI["u"].get(ist["barkod"]) or {"barkod": ist["barkod"], "ad": ist["ad"], "fiyat": ist["fiyat"]}
        self.onizleme = self.ImageTk.PhotoImage(etiket_ciz(u).resize((232, 160)))
        self.prev.config(image=self.onizleme, width=232, height=160)

    def bas(self, iid):
        ist = self.istek[iid]
        if ist["durum"] == "Yazdırıldı":
            return True
        try:
            istegi_bas(ist)
            ok = True
        except Exception as e:
            ist["durum"] = "Hata"
            self.mb.showerror("Yazdırılamadı", f"{ist['ad']}\n\n{e}")
            ok = False
        self.goster(iid)
        return ok

    def yazdir_secili(self):
        s = self.tv.selection()
        if not s:
            self.mb.showinfo("Hızlı Fiyat", "Önce listeden istek seçin.")
            return
        for iid in s:
            if not self.bas(iid):
                break
        self.bekleyen_say()

    def yazdir_hepsi(self):
        for iid, ist in list(self.istek.items()):
            if ist["durum"] == "Onay bekliyor" and not self.bas(iid):
                break
        self.bekleyen_say()

    def kaldir(self):
        for iid in self.tv.selection():
            self.tv.delete(iid)
            self.istek.pop(iid, None)
        self.bekleyen_say()

    def one_getir(self):
        try:
            self.r.deiconify()
            self.r.lift()
            self.r.attributes("-topmost", True)
            self.r.after(900, lambda: self.r.attributes("-topmost", False))
            self.r.bell()
        except Exception:
            pass

    def dongu(self):
        yeni = False
        while True:
            try:
                ist = GELEN.get_nowait()
            except queue.Empty:
                break
            self.ekle(ist)
            yeni = True
            if CFG["otomatik_yazdir"]:
                self.bas(self.tv.get_children()[0])
        if yeni:
            self.bekleyen_say()
            if self.bekleyen:
                self.one_getir()
        self.r.after(700, self.dongu)

    def kapat(self):
        if self.mb.askyesno("Hızlı Fiyat", "Kapatırsanız telefon bağlanamaz ve yazdırma istekleri gelmez.\nKapatılsın mı?"):
            self.r.destroy()

def main():
    cfg_yukle()
    if "--deneme" in sys.argv:
        etiket_ciz({"barkod": "8680508952371", "ad": "SEHER SPORCU ATLET", "fiyat": 100.0}).save(os.path.join(BASE, "deneme.png"))
        return
    try:
        sunucu_baslat()
    except OSError as e:
        import tkinter, tkinter.messagebox as mb
        tkinter.Tk().withdraw()
        mb.showerror("Hızlı Fiyat", f"Port {CFG['port']} kullanılamıyor. Uygulama zaten açık olabilir.\n\n{e}")
        return
    Uygulama().r.mainloop()

if __name__ == "__main__":
    main()

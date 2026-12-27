#! python3
# -*- coding: utf-8 -*-
"""
Model Dökümü v1.0 (Rhino 8, Python 3)

Rhino kullanmayan birine modeli anlatmak için dört dosya hazırlar:
    parça listesi (Excel için .csv), görünüş resimleri (.png), ikisini birleştiren PDF ve bütün ölçüler (.json).
Aynı ad, katman, ölçü ve hacimdeki parçalar tek satırda toplanır, adedi yazılır. Bloklar parçalarına açılır.
Modele hiçbir şey eklemez, hiçbir şeyi değiştirmez.

Kurulum: kurulum.py bir kez çalıştırılır. Sonra komut satırına ModelDokumu yazılır.

Yazar: Aybars Yılmaz (Claude Code ile birlikte geliştirildi). MIT lisansı.
"""
import ctypes
import json
import math
import os
import time
import traceback

try:
    import Rhino
    import scriptcontext as sc
    import System
    import Rhino.Geometry as rg
    import Eto.Drawing as drawing
    import Eto.Forms as forms
    IN_RHINO = True
except ImportError:
    IN_RHINO = False

ARAC, SURUM = "Model Dökümü", "1.0"
GORUNUSLER = [      # anahtar, ad, bakış yönü, yukarı yön, paralel mi
    ("perspektif", "Perspektif", (-0.7, 1.0, -0.55), (0, 0, 1), False),
    ("ust", "Üst", (0, 0, -1), (0, 1, 0), True),
    ("on", "Ön", (0, 1, 0), (0, 0, 1), True),
    ("sag", "Sağ", (-1, 0, 0), (0, 0, 1), True)]
BOYUTLAR = [(1600, 1200), (2400, 1800), (3200, 2400)]
VARSAYILAN = {"yaz": ["csv", "pdf", "png", "json"], "gorunusler": [g[0] for g in GORUNUSLER], "mod": "Shaded", "boyut": 0, "beyaz": True}

# ---------------------------------------------------------------------------
# ORTAK YARDIMCILAR (yedi araçta da aynıdır; her araç tek başına çalışsın diye dosyanın içinde durur)
# ---------------------------------------------------------------------------

NOT_METNI = "Ön kontrol – mühendislik doğrulaması yerine geçmez."
IZ = "rhino_testi"                     # sonuç nesnelerine yazılan iz; testler bu nesneleri parça saymaz
KIRMIZI, YESIL, TURUNCU, GRI = (214, 64, 56), (46, 158, 91), (222, 138, 32), (128, 136, 144)


class Iptal(Exception):
    """Kullanıcı Esc'ye bastı ya da seçimi bıraktı."""


def sayi(v, hane=2):
    """Türkçe yazım: binlik nokta, ondalık virgül (1.123,57)"""
    return "{:,.{}f}".format(v, hane).translate({44: 46, 46: 44})


def csv_sayi(v, hane=2):
    """Excel'in sayı olarak okuması için binlik ayraçsız"""
    return "" if v is None else ("%.*f" % (hane, v)).replace(".", ",")


def sayi_oku(metin):
    """'0,02' de '0.02' de aynı sayıdır. İkisi birlikte geçerse sondaki ondalıktır."""
    m = metin.strip().replace(" ", "")
    if "," in m and "." in m:
        m = m.replace("." if m.rfind(",") > m.rfind(".") else ",", "")
    return float(m.replace(",", "."))


def binlik(n):
    return "{:,}".format(int(n)).replace(",", ".")


def buyuk(metin):
    """Türkçe büyük harf: i -> İ"""
    return metin.replace("i", "İ").replace("ı", "I").upper()


# --- dosyalar
def cikti_kok(belge):
    """Rapor ve ayar dosyalarının yolu (uzantısız): modelin yanı, olmazsa Belgeler\\RhinoTestleri"""
    if belge.Path:
        klasor, ad = os.path.split(os.path.splitext(belge.Path)[0])
        if os.access(klasor, os.W_OK):
            return os.path.join(klasor, ad)
    else:
        ad = "adsiz"
    klasor = os.path.join(System.Environment.GetFolderPath(System.Environment.SpecialFolder.MyDocuments), "RhinoTestleri")
    if not os.path.isdir(klasor):
        os.makedirs(klasor)
    return os.path.join(klasor, ad)


def json_oku(yol):
    if not os.path.isfile(yol):
        return {}
    try:
        with open(yol, encoding="utf-8-sig") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except ValueError:
        print("Ayar dosyası okunamadı, varsayılan değerler kullanılıyor: " + yol)
        return {}


def json_yaz(yol, veri):
    with open(yol, "w", encoding="utf-8") as f:
        json.dump(veri, f, ensure_ascii=False, indent=1)


def ayar_oku(belge, yol):
    """Modelin yanındaki ayar dosyası. Kaydedilmemiş belge, başka bir modelden kalan ayarı okumaz."""
    return json_oku(yol) if belge.Path or sc.sticky.get(IZ + yol) == belge.RuntimeSerialNumber else {}


def ayar_yaz(belge, yol, veri):
    json_yaz(yol, veri)
    sc.sticky[IZ + yol] = belge.RuntimeSerialNumber


def metin_yaz(yol, metin):
    with open(yol, "w", encoding="utf-8-sig") as f:
        f.write(metin + "\n")


def csv_yaz(yol, satirlar):
    """Türkçe Excel için: ';' ayraçlı, BOM'lu"""
    def hucre(v):
        v = str(v).replace(";", ",").replace("\r", " ").replace("\n", " ")
        return "'" + v if v[:1] in ("=", "@", "+") or v[:1] == "-" and not v[1:2].isdigit() else v     # parça adı formül sayılmasın
    with open(yol, "w", encoding="utf-8-sig", newline="") as f:
        f.write("".join(";".join(hucre(v) for v in s) + "\r\n" for s in satirlar))


# --- modeli okuma
def mm_carpani(belge):
    """Model birimi -> mm. Hesaplar hep mm ile yapılır."""
    return Rhino.RhinoMath.UnitScale(belge.ModelUnitSystem, Rhino.UnitSystem.Millimeters)


def birim_notu(belge):
    if belge.ModelUnitSystem == Rhino.UnitSystem.Millimeters:
        return ""
    return "Model birimi mm değil (%s); ölçüler hesapta mm'ye çevrilir." % belge.GetUnitSystemName(True, False, True, True)


def bizim(nesne):
    return bool(nesne.Attributes.GetUserString(IZ))


def gorunen_nesneler(belge):
    a = Rhino.DocObjects.ObjectEnumeratorSettings()
    a.HiddenObjects, a.LockedObjects, a.DeletedObjects = False, True, False
    return [n for n in belge.Objects.GetObjectList(a) if n.Visible and belge.Layers[n.Attributes.LayerIndex].IsVisible and not bizim(n)]


TUR_ADI = {"Curve": "eğri", "Point": "nokta", "PointSet": "nokta bulutu", "Annotation": "yazı ya da ölçü", "TextDot": "etiket", "Mesh": "ağ (mesh)",
           "Surface": "açık yüzey", "Brep": "açık yüzey", "Extrusion": "açık yüzey", "SubD": "açık yüzey", "Hatch": "tarama", "Light": "ışık"}


class Parca(object):
    """Modeldeki bir kapalı katı. brep mm cinsindendir."""

    def __init__(self, ad, katman, kimlik, brep):
        self.ad, self.katman, self.kimlik, self.brep = ad, katman, kimlik, brep


def parcalari_oku(belge, yalniz=None):
    """Görünen kapalı katılar -> [Parca], {atlanan tür: sayı}. Bloklar parçalarına açılır."""
    c = mm_carpani(belge)
    olcek = rg.Transform.Scale(rg.Point3d.Origin, c)
    liste, atlanan, sayac = [], {}, {}

    def ekle(nesne, donusum, kimlik):
        g = nesne.Geometry
        katman = belge.Layers[nesne.Attributes.LayerIndex].Name
        b = g.DuplicateBrep() if isinstance(g, rg.Brep) else g.ToBrep() if isinstance(g, (rg.Extrusion, rg.SubD)) else None
        if b is None or not b.IsSolid:
            tur = TUR_ADI.get(str(g.ObjectType), str(g.ObjectType))
            atlanan[tur] = atlanan.get(tur, 0) + 1
            return
        if donusum is not None:
            b.Transform(donusum)
        if c != 1.0:
            b.Transform(olcek)
        if b.SolidOrientation == rg.BrepSolidOrientation.Inward:
            b.Flip()
        ad = nesne.Attributes.Name or katman
        sayac[ad] = sayac.get(ad, 0) + 1
        liste.append(Parca(ad if sayac[ad] == 1 else "%s (%d)" % (ad, sayac[ad]), katman, kimlik, b))

    def gez(nesne, donusum, kimlik):
        if isinstance(nesne, Rhino.DocObjects.InstanceObject):
            t = nesne.InstanceXform if donusum is None else donusum * nesne.InstanceXform
            for alt in nesne.InstanceDefinition.GetObjects():
                gez(alt, t, kimlik)
        else:
            ekle(nesne, donusum, kimlik)
    for nesne in gorunen_nesneler(belge):
        if yalniz is None or str(nesne.Id) in yalniz:
            gez(nesne, None, str(nesne.Id))
    return liste, atlanan


def uyar(ad, kalip):
    """Parça adı kalıba uyuyor mu? 'Vida' kalıbı 'Vida' ve 'Vida (2)' adlarına uyar; * ve ? kullanılabilir."""
    from fnmatch import fnmatchcase
    kok = ad.split(" (")[0]
    return kalip in (ad, kok) or fnmatchcase(ad, kalip) or fnmatchcase(kok, kalip)


def secilen_parcalar(kimlikler):
    """Seçilen nesnelerdeki kapalı katılar -> (adlar, kimlikler), aynı sırada"""
    P = [p for p in parcalari_oku(sc.doc)[0] if p.kimlik in kimlikler]
    if not P:
        mesaj("Seçimde kapalı katı yok.")
        raise Iptal()
    return [p.ad for p in P], [p.kimlik for p in P]


def hareketliler(parcalar, t):
    """Harekete katılan parçalar -> (sıra numaraları, modelde olmayan adlar). Kimliğiyle, parça yeniden çizildiyse adıyla tanınır."""
    oynar, eksik = set(), []
    kimlikler = t.get("kimlikler") or [None] * len(t["parcalar"])
    for ad, k in zip(t["parcalar"], kimlikler):
        b = set(i for i, p in enumerate(parcalar) if p.kimlik == k) or set(i for i, p in enumerate(parcalar) if uyar(p.ad, ad))
        oynar |= b
        if not b:
            eksik.append(ad)
    return sorted(oynar), eksik


def eksik_notu(eksik):
    return "Harekette adı geçen parça modelde yok: %s. Hesap kalan parçalarla yapılır." % ", ".join(eksik)


def atlanan_metni(atlanan):
    return ", ".join("%d %s" % (n, t) for t, n in sorted(atlanan.items(), key=lambda q: -q[1]))


# --- sonuçları modele yazma
def isaretleri_sil(belge, arac):
    """Bu aracın önceki sonuç nesnelerini ve boş kalan katmanlarını siler."""
    a = Rhino.DocObjects.ObjectEnumeratorSettings()
    a.HiddenObjects = a.LockedObjects = True
    for n in [n for n in belge.Objects.GetObjectList(a) if n.Attributes.GetUserString(IZ) == arac]:
        belge.Objects.Delete(n, True, True)
    for l in sorted((l for l in belge.Layers if not l.IsDeleted and l.GetUserString(IZ) == arac), key=lambda l: -l.FullPath.count("::")):
        if not belge.Objects.FindByLayer(l) and l.Index != belge.Layers.CurrentLayerIndex:
            belge.Layers.Purge(l.Index, True)


class Cizici(object):
    """Sonuçları 'Araç adı::alt katman' düzeninde, tek geri alma adımıyla modele ekler. Ölçüler mm gelir."""

    def __init__(self, belge, arac):
        self.belge, self.arac, self.kimlikler = belge, arac, []
        self.geri = rg.Transform.Scale(rg.Point3d.Origin, 1.0 / mm_carpani(belge))

    def __enter__(self):
        self.kayit = self.belge.BeginUndoRecord(self.arac)
        self.belge.Views.RedrawEnabled = False
        isaretleri_sil(self.belge, self.arac)
        self.ust, self.alt = None, {}
        return self

    def __exit__(self, *_):
        self.belge.Views.RedrawEnabled = True
        self.belge.EndUndoRecord(self.kayit)
        self.belge.Views.Redraw()

    def _katman(self, ad, ust, renk):
        yol = ad if ust is None else ust.FullPath + "::" + ad
        i = self.belge.Layers.FindByFullPath(yol, -1)
        if i < 0:
            l = Rhino.DocObjects.Layer()
            l.Name, l.Color = ad, System.Drawing.Color.FromArgb(*renk)
            if ust is not None:
                l.ParentLayerId = ust.Id
            l.SetUserString(IZ, self.arac)
            i = self.belge.Layers.Add(l)
        return self.belge.Layers[i]

    def ekle(self, geometri, katman, ad, renk):
        self.ust = self.ust or self._katman(self.arac, None, GRI)
        if katman not in self.alt:
            self.alt[katman] = self._katman(katman, self.ust, renk)
        oz = Rhino.DocObjects.ObjectAttributes()
        oz.LayerIndex, oz.Name = self.alt[katman].Index, ad
        oz.ObjectColor = System.Drawing.Color.FromArgb(*renk)
        oz.ColorSource = Rhino.DocObjects.ObjectColorSource.ColorFromObject
        oz.SetUserString(IZ, self.arac)
        if isinstance(geometri, rg.Point3d):
            geometri = rg.Point(geometri)
        g = geometri.Duplicate()
        g.Transform(self.geri)
        k = self.belge.Objects.Add(g, oz)
        if str(k) != "00000000-0000-0000-0000-000000000000":
            self.kimlikler.append(k)
        return k

    def etiket(self, metin, nokta, renk, katman="Etiket"):
        d = rg.TextDot(metin, nokta)
        d.FontHeight = 13
        return self.ekle(d, katman, metin, renk)


# --- Rhino'da seçim (pencere kapalıyken, komut satırından)
def nesne_sec(istek, en_az=1, secili=None):
    """Kullanıcıya nesne seçtirir -> [nesne kimliği]. Esc'de Iptal."""
    belge = sc.doc
    belge.Objects.UnselectAll()
    for k in secili or []:
        belge.Objects.Select(System.Guid(k))
    g = Rhino.Input.Custom.GetObject()
    g.SetCommandPrompt(istek)
    g.GeometryFilter = (Rhino.DocObjects.ObjectType.Brep | Rhino.DocObjects.ObjectType.Extrusion | Rhino.DocObjects.ObjectType.SubD
                        | Rhino.DocObjects.ObjectType.InstanceReference)
    g.SubObjectSelect = False
    g.GroupSelect = True
    g.EnablePreSelect(bool(secili), True)
    g.EnableUnselectObjectsOnExit(True)
    g.DeselectAllBeforePostSelect = False
    g.GetMultiple(en_az, 0)
    if g.CommandResult() != Rhino.Commands.Result.Success:
        raise Iptal()
    k = [str(g.Object(i).ObjectId) for i in range(g.ObjectCount)]
    belge.Objects.UnselectAll()
    belge.Views.Redraw()
    return k


def nokta_sec(istek, taban=None, bos_olur=False):
    """Kullanıcıya nokta seçtirir -> (x, y, z) mm. bos_olur ise Enter'da None döner."""
    c = mm_carpani(sc.doc)
    g = Rhino.Input.Custom.GetPoint()
    g.SetCommandPrompt(istek)
    if taban is not None:
        p = rg.Point3d(*[v / c for v in taban])
        g.SetBasePoint(p, True)
        g.DrawLineFromPoint(p, True)
    g.AcceptNothing(bos_olur)
    r = g.Get()
    if r == Rhino.Input.GetResult.Nothing and bos_olur:
        return None
    if g.CommandResult() != Rhino.Commands.Result.Success:
        raise Iptal()
    p = g.Point()
    return (p.X * c, p.Y * c, p.Z * c)


# --- uzun işler
def esc_basildi():
    """Rhino öndeyken Esc'ye basıldı mı? Script komut olarak çalışırken Rhino'nun Esc olayı gelmediği için tuşa doğrudan bakılır."""
    if os.name != "nt":
        return False
    u, surec_no = ctypes.windll.user32, ctypes.c_ulong()
    basildi = u.GetAsyncKeyState(27) & 0x8001          # basılı ya da son bakıştan beri basılmış
    u.GetWindowThreadProcessId(ctypes.c_void_p(u.GetForegroundWindow()), ctypes.byref(surec_no))
    return bool(basildi) and surec_no.value == os.getpid()


class Ilerleme(object):
    """Komut satırında ve durum çubuğunda ilerleme gösterir, Esc'ye basılınca işi keser."""

    def __init__(self, metin, toplam):
        self.metin, self.toplam, self.kes, self.son, self.yer = metin, max(1, int(toplam)), False, 0.0, 0
        self.ek, self.yazi = "", None      # ek: yüzde yerine yazılacak bilgi

    def _yaz(self, i):
        Rhino.UI.StatusBar.UpdateProgressMeter(int(i), True)
        # Rhino durum çubuğundaki göstergeyi dar pencerede çizmiyor; komut satırı her zaman görünür
        yazi = "%s: %s. Durdurmak için Esc" % (self.metin, self.ek or "%%%d" % (100 * i // self.toplam))
        if yazi != self.yazi:
            self.yazi = yazi
            Rhino.RhinoApp.SetCommandPrompt(yazi)
        Rhino.RhinoApp.Wait()

    def _esc(self, gonderen, e):
        self.kes = True

    def __enter__(self):
        Rhino.RhinoApp.EscapeKeyPressed += self._esc
        esc_basildi()                      # önceden basılmış Esc sayılmaz
        Rhino.UI.StatusBar.ShowProgressMeter(0, self.toplam, self.metin, True, True)
        self.onceki = Rhino.RhinoApp.CommandPrompt
        self._yaz(0)
        return self

    def __call__(self, i):
        if time.time() - self.son > 0.1 or i >= self.toplam:
            self.son = time.time()
            self.kes = esc_basildi() or self.kes
            self._yaz(min(i, self.toplam))
        if self.kes:
            t = time.time()
            while os.name == "nt" and ctypes.windll.user32.GetAsyncKeyState(27) & 0x8000 and time.time() - t < 3:
                time.sleep(0.02)           # tuş bırakılmadan dönülürse aynı Esc sıradaki pencereyi de kapatır
            Rhino.RhinoApp.Wait()
            raise Iptal()

    def __exit__(self, *_):
        Rhino.RhinoApp.EscapeKeyPressed -= self._esc
        Rhino.UI.StatusBar.HideProgressMeter()
        Rhino.RhinoApp.SetCommandPrompt(self.onceki)


# --- pencere parçaları (Eto). Python 3'te metin kendiliğinden etikete dönüşmez, o yüzden elle çevrilir.
if IN_RHINO:
    from Rhino.UI import EtoExtensions, RhinoEtoApp

    def renk_ver(rgb):
        return drawing.Color.FromArgb(*rgb)

    def etiket(metin="", kalin=False, boy=None, renk=None, en=None):
        l = forms.Label()
        l.Text = metin
        l.VerticalAlignment = forms.VerticalAlignment.Center
        if kalin or boy:
            l.Font = drawing.Font(l.Font.Family, boy or l.Font.Size, drawing.FontStyle.Bold if kalin else getattr(drawing.FontStyle, "None"))
        if renk:
            l.TextColor = renk_ver(renk)
        if en:                             # satır kaydıran etikette Eto boyu tek satır sanar, bu yüzden boy ölçülüp verilir
            l.Width, l.Wrap = en, forms.WrapMode.Word
            l.Height = int(math.ceil(l.Font.MeasureString(metin).Width * 1.06 / en)) * int(math.ceil(l.Font.LineHeight * 1.25)) + 6
        return l

    class SayiKutusu(object):
        """Virgülü de noktayı da ondalık kabul eden sayı kutusu. Yukarı ve aşağı ok tuşları değeri artırır, azaltır."""

        def __init__(self, deger, en_az, en_cok, hane, artis, en):
            self.en_az, self.en_cok, self.hane, self.artis, self.son, self.islem = float(en_az), float(en_cok), hane, float(artis), float(deger), None
            self.kutu = forms.TextBox()
            self.kutu.Width, self.kutu.TextAlignment = en, forms.TextAlignment.Right
            self.Value = deger
            self.kutu.LostFocus += lambda s, e: setattr(self, "Value", self.Value)
            self.kutu.TextChanged += lambda s, e: self.islem() if self.islem else None
            self.kutu.KeyDown += self._tus

        def _tus(self, gonderen, e):
            yon = {forms.Keys.Up: 1, forms.Keys.Down: -1}.get(e.Key)
            if yon:
                self.Value, e.Handled = self.Value + yon * self.artis, True

        @property
        def Value(self):
            try:
                self.son = min(self.en_cok, max(self.en_az, sayi_oku(self.kutu.Text)))
            except ValueError:
                pass                       # anlaşılmayan yazıda son geçerli değer kalır
            return self.son

        @Value.setter
        def Value(self, v):
            m = "%.*f" % (self.hane, min(self.en_cok, max(self.en_az, float(v))))
            self.kutu.Text = (m.rstrip("0").rstrip(".") if "." in m else m).replace(".", ",")

        @property
        def Enabled(self):
            return self.kutu.Enabled

        @Enabled.setter
        def Enabled(self, v):
            self.kutu.Enabled = v

    def sayi_kutusu(deger, en_az, en_cok, hane=0, artis=1.0, en=80):
        return SayiKutusu(deger, en_az, en_cok, hane, artis, en)

    def denetim(p):
        return etiket(p) if isinstance(p, str) else getattr(p, "kutu", p)

    def acilir(secenekler, secili=0, en=None):
        d = forms.DropDown()
        d.DataStore = [str(s) for s in secenekler]
        d.SelectedIndex = secili
        if en:
            d.Width = en
        return d

    def isaret_kutusu(metin, acik):
        k = forms.CheckBox()
        k.Text, k.Checked = metin, bool(acik)
        return k

    def metin_kutusu(metin, en=None):
        t = forms.TextBox()
        t.Text = metin or ""
        if en:
            t.Width = en
        return t

    def dugme(metin, islem, en=None):
        b = forms.Button()
        b.Text = metin
        b.Click += lambda s, e: islem()
        b.Width = en or max(90, 7 * len(metin) + 30)
        return b

    def satir(*parcalar):
        """Yan yana dizer; None esneyen boşluktur."""
        l = forms.StackLayout()
        l.Orientation, l.Spacing, l.VerticalContentAlignment = forms.Orientation.Horizontal, 6, forms.VerticalAlignment.Center
        for p in parcalar:
            if p is None:
                l.Items.Add(forms.StackLayoutItem(None, True))
            else:
                l.Items.Add(forms.StackLayoutItem(denetim(p)))
        return l

    def grup(baslik, satirlar):
        l = forms.DynamicLayout()
        l.Spacing = drawing.Size(8, 6)
        for s in satirlar:
            if isinstance(s, tuple):
                l.AddRow(*[denetim(p) for p in s])
            else:
                l.AddSeparateRow(denetim(s))
        g = forms.GroupBox()
        g.Text, g.Padding, g.Content = baslik, drawing.Padding(10, 8), l
        return g

    def tablo(sutunlar, satirlar, boy, secilince=None):
        """sutunlar: [(başlık, genişlik)], satirlar: [[metin, ...]]"""
        t = forms.GridView()
        t.Height, t.Width, t.GridLines = boy, sum(en for _, en in sutunlar) + 26, forms.GridLines.Horizontal
        for i, (baslik, en) in enumerate(sutunlar):
            s = forms.GridColumn()
            s.HeaderText, s.Width, s.DataCell, s.Resizable = baslik, en, forms.TextBoxCell(i), True
            t.Columns.Add(s)
        tablo_doldur(t, satirlar)
        if secilince:
            t.SelectionChanged += lambda s, e: secilince(t.SelectedRow) if t.SelectedRow >= 0 else None
        return t

    def tablo_doldur(t, satirlar):
        v = System.Collections.Generic.List[System.Object]()
        for s in satirlar:
            v.Add(forms.GridItem(System.Array[System.Object]([str(q) for q in s])))
        t.DataStore = v

    def mesaj(metin, baslik=None):
        forms.MessageBox.Show(RhinoEtoApp.MainWindowForDocument(sc.doc), metin, baslik or ARAC, forms.MessageBoxType.Information)

    class Pencere(object):
        """Açıkken model döndürülebilen pencere. Bir düğme bitir('...') der, goster() o metni döndürür.

        Eto penceresi türetilmez, içeride tutulur: Python 3'te iki kat türetilen .NET sınıfında Close(True) kayboluyor.
        """
        konum = None

        def __init__(self, baslik, sagda=False):
            self.dlg = forms.Dialog[bool]()
            self.dlg.Title, self.dlg.Padding, self.dlg.Resizable = baslik, drawing.Padding(12), False
            self.sonuc, self.sagda, self.odak = "iptal", sagda, None

        def yerlestir(self, satirlar, dugmeler, varsayilan, iptal):
            """dugmeler: soldan sağa düğmeler (None esneyen boşluk)"""
            l = forms.DynamicLayout()
            l.Spacing = drawing.Size(8, 8)
            for s in satirlar:
                l.AddRow(s)
            l.AddRow(satir(*dugmeler))
            self.dlg.Content, self.dlg.DefaultButton, self.dlg.AbortButton = l, varsayilan, iptal

        def bitir(self, sonuc):
            self.sonuc = sonuc
            self.dlg.Close(True)

        def _acilinca(self, gonderen, e):
            if self.sagda:
                p = RhinoEtoApp.MainWindowForDocument(sc.doc).Bounds
                self.dlg.Location = drawing.Point(int(max(p.X, p.Right - self.dlg.Width - 30)), int(p.Y + 150))
            elif type(self).konum is not None:
                self.dlg.Location = type(self).konum
            denetim(self.odak or self.dlg.DefaultButton).Focus()       # Enter ana düğmeye gitsin

        def goster(self):
            EtoExtensions.UseRhinoStyle(self.dlg)
            self.dlg.Shown += self._acilinca
            EtoExtensions.ShowSemiModal(self.dlg, sc.doc, RhinoEtoApp.MainWindowForDocument(sc.doc))
            type(self).konum = self.dlg.Location
            return self.sonuc


# --- görünüş
class Saydam(object):
    """Sonuç penceresi açıkken parçaları saydam gösterir, kapanınca eski görünüşe döner."""

    def __init__(self, belge):
        self.belge, self.eski = belge, {}
        self.kamera = [(v.ActiveViewport, Rhino.DocObjects.ViewportInfo(v.ActiveViewport)) for v in belge.Views]

    def kamerayi_geri_al(self):
        for vp, k in self.kamera:
            vp.SetViewProjection(k, True)
        self.belge.Views.Redraw()

    def ac(self, acik=True):
        for v in self.belge.Views:
            vp = v.ActiveViewport
            if acik:
                self.eski.setdefault(vp.Id, vp.DisplayMode)
                m = Rhino.Display.DisplayModeDescription.GetDisplayMode(Rhino.Display.DisplayModeDescription.GhostedId)
                if m is not None:
                    vp.DisplayMode = m
            elif vp.Id in self.eski:
                vp.DisplayMode = self.eski.pop(vp.Id)
        self.belge.Views.Redraw()


def yaklas(belge, kutu, pay=2.5):
    """Bütün görünüşleri mm cinsinden verilen kutuya yaklaştırır."""
    if not kutu.IsValid:
        return
    k = rg.BoundingBox(kutu.Min, kutu.Max)
    if pay:                                # pay 0 ise kutunun kendisi ekrana sığdırılır
        r = max(k.Diagonal.Length * pay / 2.0, 1.0)
        k = rg.BoundingBox(k.Center - rg.Vector3d(r, r, r), k.Center + rg.Vector3d(r, r, r))
    k.Transform(rg.Transform.Scale(rg.Point3d.Origin, 1.0 / mm_carpani(belge)))
    for v in belge.Views:
        v.ActiveViewport.ZoomBoundingBox(k)
    belge.Views.Redraw()


def hata_goster():
    """Beklenmeyen hatayı komut satırına ve bir pencereye yazar; model olduğu gibi kalır."""
    h = traceback.format_exc()
    print(h)
    mesaj("Beklenmeyen bir hata oldu, model değiştirilmedi.\n\n%s\n\nAyrıntı komut geçmişinde (F2)." % h.strip().splitlines()[-1])


# ---------------------------------------------------------------------------
# 1) ÖLÇME
# ---------------------------------------------------------------------------

def olc(g):
    """Nesnenin ölçüsü (mm), hacmi ve yüzey alanı"""
    k = g.GetBoundingBox(True)
    r = dict(tur=str(g.ObjectType), boyut=[round(v, 2) for v in (k.Max.X - k.Min.X, k.Max.Y - k.Min.Y, k.Max.Z - k.Min.Z)], konum=[round(v, 2) for v in (k.Min.X, k.Min.Y, k.Min.Z)])
    if isinstance(g, (rg.Brep, rg.Extrusion, rg.SubD)):
        r["kati"] = bool(g.IsSolid)
    elif isinstance(g, rg.Mesh):
        r["kati"] = bool(g.IsClosed)
    if "kati" in r:
        a = rg.AreaMassProperties.Compute(g)
        r["alan_cm2"] = round(a.Area / 100, 2) if a else None
        if r["kati"]:
            v = rg.VolumeMassProperties.Compute(g)
            r["hacim_cm3"] = round(abs(v.Volume) / 1000, 3) if v else 0.0
    elif isinstance(g, rg.Curve):
        r["uzunluk"] = round(g.GetLength(), 2)
    return r


def nesneler(belge, yalniz=None):
    """Görünen nesneler; bloklar parçalarına açılır, blok adı ayrıca yazılır."""
    liste, c = [], mm_carpani(belge)
    olcek = rg.Transform.Scale(rg.Point3d.Origin, c)

    def gez(nesne, donusum, blok, kimlik):
        if isinstance(nesne, Rhino.DocObjects.InstanceObject):
            t = nesne.InstanceXform if donusum is None else donusum * nesne.InstanceXform
            for alt in nesne.InstanceDefinition.GetObjects():
                gez(alt, t, nesne.InstanceDefinition.Name, kimlik)
            return
        g = nesne.Geometry.Duplicate()
        if donusum is not None:
            g.Transform(donusum)
        if c != 1.0:
            g.Transform(olcek)
        katman = belge.Layers[nesne.Attributes.LayerIndex]
        liste.append(dict(ad=nesne.Attributes.Name or katman.Name, katman=katman.FullPath, blok=blok, kimlik=kimlik, **olc(g)))
    for nesne in gorunen_nesneler(belge):
        if yalniz is None or str(nesne.Id) in yalniz:
            gez(nesne, None, None, str(nesne.Id))
    return liste


def parca_listesi(liste):
    """Aynı ad, katman, ölçü ve hacimdeki katılar tek satırda toplanır."""
    satir = {}
    for n in liste:
        if n.get("kati"):
            anahtar = (n["ad"], n["katman"], tuple(sorted(n["boyut"])), n["hacim_cm3"])
            s = satir.setdefault(anahtar, dict(n, adet=0, kimlikler=[]))
            s["adet"] += 1
            s["kimlikler"].append(n["kimlik"])
    return sorted(satir.values(), key=lambda n: (n["katman"], n["ad"]))


def toplam_hacim(parcalar):
    return sum(n["hacim_cm3"] * n["adet"] for n in parcalar)


# ---------------------------------------------------------------------------
# 2) DOSYALAR
# ---------------------------------------------------------------------------

def goruntu_al(belge, kok, d, ilerle=lambda i: None):
    """Kendi açtığı geçici pencerede resim çeker, kullanıcının görünüşlerine dokunmaz. -> [(ad, dosya)]"""
    en, boy = BOYUTLAR[d["boyut"]]
    pencere = belge.Views.Add("dokum", Rhino.Display.DefinedViewportProjection.Perspective, System.Drawing.Rectangle(0, 0, 800, 600), True)
    vp, yazilan = pencere.ActiveViewport, []
    mod = Rhino.Display.DisplayModeDescription.FindByName(d["mod"])
    try:
        if mod is not None:
            vp.DisplayMode = mod
        vp.ConstructionGridVisible = vp.ConstructionAxesVisible = vp.WorldAxesVisible = False
        for sira, (anahtar, ad, bakis, ust, paralel) in enumerate(GORUNUSLER):
            if anahtar not in d["gorunusler"]:
                continue
            if paralel:
                vp.ChangeToParallelProjection(True)
            else:
                vp.ChangeToPerspectiveProjection(True, 60.0)
            vp.SetCameraDirection(rg.Vector3d(*[float(v) for v in bakis]), True)
            vp.CameraUp = rg.Vector3d(*[float(v) for v in ust])
            vp.ZoomExtents()
            pencere.Redraw()
            Rhino.RhinoApp.Wait()
            c = Rhino.Display.ViewCapture()
            c.Width, c.Height, c.ScaleScreenItems = en, boy, False
            c.DrawAxes = c.DrawGrid = c.DrawGridAxes = False
            c.TransparentBackground = d["beyaz"]
            resim = c.CaptureToBitmap(pencere)
            if resim is None:
                continue
            if d["beyaz"]:
                b = System.Drawing.Bitmap(en, boy, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                f = System.Drawing.Graphics.FromImage(b)
                f.Clear(System.Drawing.Color.White)
                f.DrawImage(resim, 0, 0, en, boy)
                f.Dispose()
                resim.Dispose()
                resim = b
            yol = "%s_%s.png" % (kok, anahtar)
            resim.Save(yol, System.Drawing.Imaging.ImageFormat.Png)
            resim.Dispose()
            yazilan.append((ad, yol))
            ilerle(sira + 1)
    finally:
        pencere.Close()
    return yazilan


BASLIKLAR = ["Parça", "Katman", "Adet", "X (mm)", "Y (mm)", "Z (mm)", "Hacim (cm³)", "Yüzey (cm²)"]


def parca_csv(yol, parcalar):
    csv_yaz(yol, [BASLIKLAR] + [[n["ad"], n["katman"], n["adet"]] + [csv_sayi(b) for b in n["boyut"]] + [csv_sayi(n["hacim_cm3"], 3), csv_sayi(n["alan_cm2"])] for n in parcalar])


def pdf_yaz(yol, model, parcalar, resimler, alt_satir):
    """A4 yatay: Solda görünüşler, sağda parça listesi. Sığmayan satırlar sonraki sayfalara geçer."""
    DPI, F = 300, 300 / 25.4                       # F: 1 mm kaç nokta
    pdf = Rhino.FileIO.FilePdf.Create()
    yazi, kalin = Rhino.DocObjects.Font("Arial"), Rhino.DocObjects.Font("Arial", Rhino.DocObjects.Font.FontWeight.Bold, Rhino.DocObjects.Font.FontStyle.Upright, False, False)
    koyu, gri, acik = System.Drawing.Color.FromArgb(28, 34, 40), System.Drawing.Color.FromArgb(110, 118, 126), System.Drawing.Color.FromArgb(205, 210, 215)
    H, V = Rhino.DocObjects.TextHorizontalAlignment, Rhino.DocObjects.TextVerticalAlignment

    def metin(s, m, x, y, punto, font=None, renk=None, hiza=H.Left):
        pdf.DrawText(s, m, x * F, y * F, punto, font or yazi, renk or koyu, System.Drawing.Color.Empty, 0.0, 0.0, hiza, V.Bottom)

    def cizgi(s, x0, x1, y):
        pdf.DrawLine(s, System.Drawing.PointF(x0 * F, y * F), System.Drawing.PointF(x1 * F, y * F), acik, 0.15 * F)

    def kisalt(m, harf):
        return m if len(m) <= harf else m[:harf - 1] + "…"

    def liste(s, satirlar, x, y, en):
        """Parça listesinin bir bölümünü çizer. Sütunlar sağdan hizalanır."""
        S = [("Parça", 0, H.Left), ("Adet", 0.50, H.Right), ("Ölçü (mm)", 0.80, H.Right), ("cm³", 1.0, H.Right)]
        for ad, o, hiza in S:
            metin(s, ad, x + o * en, y, 7.5, kalin, gri, hiza)
        cizgi(s, x, x + en, y + 1.6)
        for i, n in enumerate(satirlar):
            yy = y + 6.4 + i * 5.6
            olcu = " × ".join(sayi(b, 1).replace(",0", "") for b in n["boyut"])
            for (_, o, hiza), m in zip(S, (kisalt(n["ad"], int(en * 0.2)), str(n["adet"]), olcu, sayi(n["hacim_cm3"], 2))):
                metin(s, m, x + o * en, yy, 8, None, None, hiza)
            cizgi(s, x, x + en, yy + 1.5)

    def sayfa(baslik):
        s = pdf.AddPage(int(297 * F), int(210 * F), DPI)
        metin(s, baslik, 14, 20, 18, kalin)
        metin(s, alt_satir, 14, 27, 9, None, gri)
        return s
    s = sayfa(model)
    kalan, SATIR = parcalar, 28                    # bir sayfaya sığan satır
    if resimler:
        gen, yuk = 78.0, 58.5
        for i, (ad, dosya) in enumerate(resimler[:4]):
            x, y = 14 + (i % 2) * (gen + 4), 38 + (i // 2) * (yuk + 14)
            b = System.Drawing.Bitmap(dosya)
            pdf.DrawBitmap(s, b, x * F, y * F, gen * F, yuk * F, 0.0)
            b.Dispose()
            metin(s, ad, x, y + yuk + 5, 8, None, gri)
        liste(s, kalan[:SATIR], 182, 40, 101)
        kalan = kalan[SATIR:]
        s = sayfa(model) if kalan else s
    while kalan:
        liste(s, kalan[:SATIR], 14, 40, 269)
        kalan = kalan[SATIR:]
        s = sayfa(model) if kalan else s
    pdf.Write(yol)


def alt_satir(liste, parcalar):
    return "%d nesne, %d farklı katı parça, toplam %s cm³. Döküm tarihi %s" % (len(liste), len(parcalar), sayi(toplam_hacim(parcalar), 1), time.strftime("%d.%m.%Y"))


def dokum_yaz(belge, klasor, d, yalniz=None, ilerle=lambda i: None):
    """-> (nesne listesi, parça listesi, yazılan dosyalar)"""
    if not os.path.isdir(klasor):
        os.makedirs(klasor)
    model = os.path.splitext(os.path.basename(belge.Path))[0] if belge.Path else "adsiz"
    kok, dosyalar = os.path.join(klasor, model), []
    L = nesneler(belge, yalniz)
    P = parca_listesi(L)
    ilerle(1)
    if "csv" in d["yaz"]:
        parca_csv(kok + "_parcalar.csv", P)
        dosyalar.append(kok + "_parcalar.csv")
    if "json" in d["yaz"]:
        sade = lambda n: {k: v for k, v in n.items() if k not in ("kimlik", "kimlikler")}
        json_yaz(kok + "_dokum.json", dict(model=model, birim="mm", nesne=len(L), parcalar=[sade(n) for n in P], nesneler=[sade(n) for n in L]))
        dosyalar.append(kok + "_dokum.json")
    resimler = goruntu_al(belge, kok, d, lambda i: ilerle(1 + i)) if "png" in d["yaz"] or "pdf" in d["yaz"] else []
    if "pdf" in d["yaz"]:
        pdf_yaz(kok + "_dokum.pdf", model, P, resimler, alt_satir(L, P))
        dosyalar.append(kok + "_dokum.pdf")
    for _, y in resimler:
        if "png" in d["yaz"]:
            dosyalar.append(y)
        else:
            os.remove(y)
    ilerle(6)
    return L, P, dosyalar


# ---------------------------------------------------------------------------
# 3) PENCERELER
# ---------------------------------------------------------------------------

if IN_RHINO:
    class AyarPenceresi(Pencere):
        def __init__(self, d, adet):
            super().__init__("%s v%s – Rhino kullanmayana modeli anlat" % (ARAC, SURUM))
            self.d = d
            secenek = ["Görünen bütün nesneler"] + (["Yalnız seçtiklerim (%d)" % len(d["_secili"])] if d["_secili"] else [])
            self.kapsam = acilir(secenek, len(secenek) - 1, 250)
            self.klasor = metin_kutusu(d["_klasor"], 400)
            Y = [("csv", "Parça listesi (Excel için .csv)"), ("pdf", "Resimli parça listesi (.pdf)"), ("png", "Görünüş resimleri (.png)"), ("json", "Bütün ölçüler (.json)")]
            self.yaz = {a: isaret_kutusu(m, a in d["yaz"]) for a, m in Y}
            self.g = {g[0]: isaret_kutusu(g[1], g[0] in d["gorunusler"]) for g in GORUNUSLER}
            self.modlar = [str(m.EnglishName) for m in Rhino.Display.DisplayModeDescription.GetDisplayModes()]
            self.mod = acilir(self.modlar, self.modlar.index(d["mod"]) if d["mod"] in self.modlar else 0, 160)
            self.boyut = acilir(["%d × %d" % b for b in BOYUTLAR], d["boyut"], 130)
            self.beyaz = isaret_kutusu("Beyaz zemin", d["beyaz"])
            tamam, vazgec = dugme("Dökümü al", lambda: self.bitir("calistir")), dugme("İptal", lambda: self.bitir("iptal"))
            g1 = [satir("Kapsam", self.kapsam, dugme("Modelden seç…", lambda: self.bitir("sec")))]
            if birim_notu(sc.doc):
                g1.append(etiket(birim_notu(sc.doc), renk=TURUNCU, en=500))
            self.yerlestir([grup("Model", g1), grup("Hazırlanacak dosyalar", [(self.yaz["csv"], self.yaz["pdf"]), (self.yaz["png"], self.yaz["json"])]),
                            grup("Resimler", [satir(*[self.g[g[0]] for g in GORUNUSLER]), satir("Görünüm", self.mod, "Boyut", self.boyut, self.beyaz)]),
                            grup("Çıktı klasörü", [satir(self.klasor, dugme("Seç…", self._klasor_sec))]), etiket("Model değişmez.", renk=GRI)], [None, tamam, vazgec], tamam, vazgec)

        def _klasor_sec(self):
            s = forms.SelectFolderDialog()
            s.Title = "Dökümün yazılacağı klasör"
            if s.ShowDialog(self.dlg) == forms.DialogResult.Ok:
                self.klasor.Text = s.Directory

        def oku(self):
            self.d.update(yaz=[a for a, k in self.yaz.items() if k.Checked], gorunusler=[g[0] for g in GORUNUSLER if self.g[g[0]].Checked], mod=self.modlar[self.mod.SelectedIndex],
                          boyut=self.boyut.SelectedIndex, beyaz=bool(self.beyaz.Checked), _klasor=self.klasor.Text.strip().strip('"'))
            if self.kapsam.SelectedIndex == 0:
                self.d["_secili"] = None

    class SonucPenceresi(Pencere):
        def __init__(self, belge, L, P, dosyalar, klasor):
            super().__init__("%s – Sonuç" % ARAC, sagda=True)
            self.belge, self.P, self.dosyalar = belge, P, dosyalar
            self.baslik = etiket("%d farklı parça, %d adet, toplam %s cm³" % (len(P), sum(n["adet"] for n in P), sayi(toplam_hacim(P), 1)), True, 15, YESIL)
            self.t = tablo([("Parça", 130), ("Katman", 120), ("Adet", 45), ("Ölçü X × Y × Z (mm)", 180), ("Hacim (cm³)", 85), ("Yüzey (cm²)", 85)],
                           [[n["ad"], n["katman"], n["adet"], " × ".join(sayi(b, 1) for b in n["boyut"]), sayi(n["hacim_cm3"], 2), sayi(n["alan_cm2"] or 0, 1)] for n in P], 260, self._sec)
            ac = lambda y: System.Diagnostics.Process.Start("explorer.exe", '"%s"' % y)
            kapat = dugme("Kapat", lambda: self.bitir("kapat"))
            dugmeler = [dugme("Klasörü aç", lambda: ac(klasor))] + [dugme("PDF'i aç", lambda y=y: ac(y)) for y in dosyalar if y.endswith(".pdf")] + [None, kapat]
            acik = sum(1 for n in L if n.get("kati") is False)
            alt = "%d dosya yazıldı: %s" % (len(dosyalar), klasor)
            self.yerlestir([self.baslik, etiket(alt, renk=GRI)] + ([etiket("%d açık yüzeyin hacmi yok, listeye girmedi. Ölçüleri .json dosyasında duruyor." % acik, renk=TURUNCU)] if acik else []) +
                           [self.t, etiket("Satıra tıklayınca parça modelde seçilir.", renk=GRI)], dugmeler, kapat, kapat)

        def _sec(self, i):
            self.belge.Objects.UnselectAll()
            for k in self.P[i]["kimlikler"]:
                self.belge.Objects.Select(System.Guid(k), True)
            self.belge.Views.Redraw()


# ---------------------------------------------------------------------------
# 4) ÇALIŞTIRMA
# ---------------------------------------------------------------------------

def ayar_yolu():
    k = os.path.join(System.Environment.GetFolderPath(System.Environment.SpecialFolder.ApplicationData), "RhinoTestleri")
    if not os.path.isdir(k):
        os.makedirs(k)
    return os.path.join(k, "model_dokumu.json")


def calistir():
    belge = sc.doc
    if not gorunen_nesneler(belge):
        mesaj("Modelde görünen nesne yok. Dökümü alınacak modeli aç ya da katmanlarını görünür yap.")
        return
    d = dict(VARSAYILAN, **json_oku(ayar_yolu()))
    d.update(_klasor=cikti_kok(belge) + "_dokum", _secili=None)
    degismis = belge.Modified
    while True:
        p = AyarPenceresi(d, 0)
        secim = p.goster()
        p.oku()
        if secim == "iptal":
            print("%s: iptal edildi." % ARAC)
            return
        if secim == "sec":
            try:
                d["_secili"] = set(nesne_sec("Dökümü alınacak parçaları seç, sonra Enter'a bas"))
            except Iptal:
                pass
            continue
        if not d["yaz"]:
            mesaj("Hazırlanacak en az bir dosya işaretle.")
            continue
        try:
            with Ilerleme("Model dökümü", 6) as ilerle:
                L, P, dosyalar = dokum_yaz(belge, d["_klasor"], d, d["_secili"], ilerle)
            break
        except Iptal:
            print("%s: durduruldu." % ARAC)
            return
        except (OSError, System.IO.IOException, System.UnauthorizedAccessException, System.Runtime.InteropServices.ExternalException):
            mesaj("Dosyalar yazılamadı. Aynı adlı bir dosya Excel'de ya da PDF okuyucuda açıksa kapat, klasörün yazılabilir olduğuna bak:\n%s" % d["_klasor"])
    belge.Modified = degismis
    json_yaz(ayar_yolu(), {k: v for k, v in d.items() if not k.startswith("_")})
    SonucPenceresi(belge, L, P, dosyalar, d["_klasor"]).goster()
    belge.Objects.UnselectAll()
    belge.Views.Redraw()
    print("=" * 60)
    print("%s v%s\n%s" % (buyuk(ARAC), SURUM, alt_satir(L, P)))
    for y in dosyalar:
        print("   " + y)
    print("=" * 60)


if __name__ == "__main__" and IN_RHINO:
    try:
        calistir()
    except Exception:
        hata_goster()

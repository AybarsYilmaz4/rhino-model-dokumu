#! python3
# -*- coding: utf-8 -*-
"""Model Dökümü'nün sınanması: ölçüsü bilinen parçalarla kurulan küçük bir model. Rhino komut satırına:

    _-RunPythonScript "C:\\...\\rhino-model-dokumu\\testler\\sinama.py"

Açık modele dokunmaz. Sonuç komut geçmişine yazılır (F2).
"""
import importlib.util
import math
import os
import shutil
import sys
import tempfile
import traceback

import Rhino
import Rhino.Geometry as rg
import System

BURASI = os.path.dirname(os.path.abspath(__file__))


def arac_yukle(dosya):
    """Aracı, penceresini açmadan yükler."""
    eski, sys.dont_write_bytecode = sys.dont_write_bytecode, True
    try:
        t = importlib.util.spec_from_file_location("sinanan_" + dosya[:-3], os.path.join(os.path.dirname(BURASI), dosya))
        m = importlib.util.module_from_spec(t)
        t.loader.exec_module(m)
        return m
    finally:
        sys.dont_write_bytecode = eski


def kutu(x0, x1, y0, y1, z0, z1):
    return rg.Brep.CreateFromBox(rg.BoundingBox(x0, y0, z0, x1, y1, z1))


def silindir(r, z0, z1, x=0.0, y=0.0):
    return rg.Cylinder(rg.Circle(rg.Plane(rg.Point3d(x, y, z0), rg.Vector3d.ZAxis), r), z1 - z0).ToBrep(True, True)


def cikar(a, *digerleri):
    for b in digerleri:
        a = rg.Brep.CreateBooleanDifference(a, b, 0.001)[0]
    return a


def birlestir(*parcalar):
    return rg.Brep.CreateBooleanUnion(list(parcalar), 0.001)[0]


class Belge(object):
    """Ekranda görünmeyen geçici belge. Sınama, Rhino'da açık duran modele dokunmaz."""

    def __init__(self, birim=Rhino.UnitSystem.Millimeters):
        self.belge = Rhino.RhinoDoc.CreateHeadless(None)
        self.belge.ModelUnitSystem = birim

    def __enter__(self):
        return self.belge

    def __exit__(self, *_):
        self.belge.Dispose()


def oznitelik(belge, ad, katman="Parçalar"):
    oz, l = Rhino.DocObjects.ObjectAttributes(), belge.Layers.FindName(katman)
    oz.Name = ad
    oz.LayerIndex = l.Index if l is not None else belge.Layers.Add(katman, System.Drawing.Color.Black)
    return oz


def ekle(belge, geometri, ad, katman="Parçalar"):
    return belge.Objects.Add(geometri, oznitelik(belge, ad, katman))


class Sinama(object):
    """Karşılaştırmaları toplar, sonunda kaçının doğru çıktığını yazar."""

    def __init__(self):
        self.satirlar = []

    def bak(self, ad, beklenen, bulunan, birim="", pay=None):
        """pay: izin verilen fark; yazılmazsa binde bir"""
        iyi = abs(beklenen - bulunan) <= (1e-3 * max(1.0, abs(beklenen)) if pay is None else pay)
        self.satirlar.append((iyi, "%-52s beklenen %10.3f   bulunan %10.3f %s" % (ad, beklenen, bulunan, birim)))

    def esit(self, ad, beklenen, bulunan):
        self.satirlar.append((beklenen == bulunan, "%-52s %s" % (ad, bulunan if beklenen == bulunan else "beklenen: %s, bulunan: %s" % (beklenen, bulunan))))

    def yaz(self):
        for iyi, metin in self.satirlar:
            print(("tamam  " if iyi else "HATA   ") + metin.rstrip())
        print("%d karşılaştırmadan %d doğru" % (len(self.satirlar), sum(1 for iyi, _ in self.satirlar if iyi)))
        return all(iyi for iyi, _ in self.satirlar)


def calistir():
    D, s = arac_yukle("model_dokumu.py"), Sinama()
    with Belge() as belge:
        for x in (0, 100, 200):                                     # aynı parçadan üç tane
            ekle(belge, kutu(x, x + 20, 0, 30, 0, 40), "Takoz", "Ahşap")
        i = belge.InstanceDefinitions.Add("mil", "", rg.Point3d.Origin, silindir(5, 0, 50), oznitelik(belge, "Mil", "Çelik"))
        for x in (0, 50):                                           # aynı bloktan iki tane
            belge.Objects.AddInstanceObject(i, rg.Transform.Translation(x, 200, 0), oznitelik(belge, "Mil bloğu", "Çelik"))
        ekle(belge, rg.LineCurve(rg.Point3d(0, 0, 0), rg.Point3d(300, 0, 0)), "Eksen", "Çizgi")
        belge.Objects.Hide(ekle(belge, kutu(500, 510, 0, 10, 0, 10), "Gizli"), True)
        liste = D.nesneler(belge)
        P = D.parca_listesi(liste)
    A = {p["ad"]: p for p in P}
    s.bak("nesne sayısı (bloklar açılmış, gizli yok)", 6, len(liste))
    s.bak("farklı katı parça", 2, len(A))
    s.bak("takoz: adet", 3, A["Takoz"]["adet"])
    s.bak("takoz: hacim", 24, A["Takoz"]["hacim_cm3"], "cm³")
    s.bak("takoz: yüzey", 52, A["Takoz"]["alan_cm2"], "cm²")
    s.bak("mil: adet", 2, A["Mil"]["adet"])
    s.bak("mil: hacim", math.pi * 25 * 50 / 1000, A["Mil"]["hacim_cm3"], "cm³")
    s.bak("mil: boy", 50, A["Mil"]["boyut"][2], "mm")
    s.bak("eksen: uzunluk", 300, [n for n in liste if n["ad"] == "Eksen"][0]["uzunluk"], "mm")
    s.bak("toplam hacim", 3 * 24 + 2 * math.pi * 25 * 50 / 1000, D.toplam_hacim(P), "cm³", 0.01)

    tmp = tempfile.mkdtemp(prefix="dokum_sinama_")                  # Excel dosyası: ayraç, ondalık virgül ve satır sayısı
    try:
        yol = os.path.join(tmp, "parcalar.csv")
        D.parca_csv(yol, P)
        with open(yol, encoding="utf-8-sig") as f:
            satir = [r.rstrip("\r\n").split(";") for r in f if r.strip()]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    s.esit("csv: başlık", D.BASLIKLAR, satir[0])
    takoz = [r for r in satir if r[0] == "Takoz"][0]
    s.esit("csv: takoz satırı", ["Takoz", "Ahşap", "3", "20,00", "30,00", "40,00", "24,000", "52,00"], takoz)

    with Belge(Rhino.UnitSystem.Inches) as belge:
        ekle(belge, kutu(0, 1, 0, 1, 0, 1), "Küp")
        n = D.nesneler(belge)[0]
    s.bak("inç modelde küp: kenar", 25.4, n["boyut"][0], "mm")
    s.bak("inç modelde küp: hacim", 2.54 ** 3, n["hacim_cm3"], "cm³")
    return s.yaz()


if __name__ == "__main__":
    try:
        calistir()
    except Exception:
        print(traceback.format_exc())

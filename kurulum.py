#! python3
# -*- coding: utf-8 -*-
"""
Kurulum: Rhino'ya 'ModelDokumu' komut kısayolunu (alias) ekler. Bir kez çalıştırmak yeter. Rhino komut satırına:

    _-RunPythonScript "<bu dosyanın yolu>"

Sonra komut satırına ModelDokumu yazılınca Model Dökümü penceresi açılır. Klasör taşınırsa kurulum yeniden çalıştırılır.
"""
import os

import Rhino

ARAC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "model_dokumu.py")
KISAYOL = "ModelDokumu"
MAKRO = '! _-RunPythonScript "%s"' % ARAC

if not os.path.isfile(ARAC):
    print("model_dokumu.py bu klasörde yok. ZIP dosyasını bir klasöre çıkar, kurulumu oradan çalıştır.")
else:
    kisayollar = Rhino.ApplicationSettings.CommandAliasList
    if kisayollar.IsAlias(KISAYOL):
        kisayollar.SetMacro(KISAYOL, MAKRO)
    else:
        kisayollar.Add(KISAYOL, MAKRO)
    print("Kısayol hazır: Komut satırına %s yaz." % KISAYOL)

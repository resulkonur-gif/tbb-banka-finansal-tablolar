#!/usr/bin/env python3
"""
TBB, PDF'ten (KAP raporlarından) okuduğumuz son çeyreği yayımladı mı?

Sitedeki öteki dönemlerin bütün banka verisi zaten TBB'den alınmış durumda; TBB'de olmayan son çeyrek(ler)
KAP raporlarından okunup siteye önizleme olarak konuyor. Bu betik TBB'ye yalnız o çeyreği sorar:

  • Hedef dönem: sitede (docs/index.html) yalnız ilk 7 bankanın değeri olan, yani KAP'tan okunmuş dönem(ler).
    Öyle dönem yoksa TBB'deki son dönemden sonraki çeyrek (bittiyse ve KAP raporları yayımlanmış olabilecekse).
  • TBB o dönemi listeliyorsa "yeni=true" yazar (GitHub Actions çıktısı); iş akışı veri hattını başlatır,
    veri hattı da TBB arşivine yalnız bu dönemi ekler ve siteyi kurar.
  • TBB'ye bağlanılamazsa 1 dk sonra bir kez daha dener; olmazsa uyarı verir (iş kırmızıya düşmez), ertesi gün
    yeniden sorulur. TBB bazı GitHub sunucularının bağlantısını zaman zaman yanıtsız bırakıyor.

    python veri_hatti/tbb_yeni_donem.py [--site docs/index.html]
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import tempfile
import time
from datetime import date
from pathlib import Path

BURADA = Path(__file__).resolve().parent
DEPO = BURADA.parent
sys.path.insert(0, str(BURADA))


def site_donemleri(html: Path) -> tuple[list[str], list[str]]:
    """(TBB dönemleri, KAP'tan okunmuş önizleme dönemleri) — solo verisine göre."""
    h = html.read_text(encoding="utf-8")
    i = h.index("const DATA = ") + len("const DATA = ")
    D, _ = json.JSONDecoder().raw_decode(h, i)
    S = D["solo"]
    sinir = len(S["T7"]) + 3
    tbb, kap = [], []
    for p in S["periods"]:
        dolu = sum(x is not None for x in (S["A"]["v"].get(p) or {}).get("16018", []))
        (tbb if dolu > sinir else kap).append(p)
    return tbb, kap


def sonraki(p: str) -> str:
    y, m = int(p[:4]), int(p[5:]) + 3
    return f"{y + 1}-03" if m > 12 else f"{y}-{m:02d}"


def son_ceyrek(bugun: date | None = None) -> str:
    n = bugun or date.today()
    ay = (n.month - 1) // 3 * 3
    return f"{n.year - 1}-12" if ay == 0 else f"{n.year}-{ay:02d}"


def cikti_yaz(**kv):
    yol = os.environ.get("GITHUB_OUTPUT")
    if yol:
        with open(yol, "a", encoding="utf-8") as f:
            for k, v in kv.items():
                f.write(f"{k}={v}\n")


def ozet(metin: str):
    print(metin, flush=True)
    yol = os.environ.get("GITHUB_STEP_SUMMARY")
    if yol:
        with open(yol, "a", encoding="utf-8") as f:
            f.write(metin + "\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--site", default=str(DEPO / "docs" / "index.html"))
    a = ap.parse_args()

    tbb, kap = site_donemleri(Path(a.site))
    hedef = kap or ([sonraki(tbb[-1])] if tbb and sonraki(tbb[-1]) <= son_ceyrek() else [])
    print(f"TBB'deki son dönem: {tbb[-1] if tbb else '—'}; KAP'tan okunan (önizleme) dönem(ler): {', '.join(kap) or '—'}")
    if not hedef:
        ozet("TBB'ye sorulacak dönem yok (bütün dönemler TBB'de).")
        cikti_yaz(yeni="false")
        return
    bas, bit = hedef[0].replace("-", ""), hedef[-1].replace("-", "")
    print(f"TBB'ye yalnız {', '.join(hedef)} soruluyor")

    import tbb_artimli
    with tempfile.TemporaryDirectory() as td:
        gecici = Path(td) / "tbb_kontrol.csv"
        komut = [sys.executable, str(DEPO / "tbb_cek.py"), "--baslangic", bas, "--bitis", bit, "--tur", "solo",
                 "--dipnotsuz", "--cikti", str(gecici)]
        for deneme in (1, 2):
            p = subprocess.run(komut, cwd=DEPO, capture_output=True, text=True, encoding="utf-8", errors="replace")
            cikti = (p.stdout or "") + (p.stderr or "")
            print("\n".join(cikti.splitlines()[-8:]))
            if p.returncode == 0:
                bulunan = sorted(set(tbb_artimli.donemler(gecici)) & {h.replace("-", "") for h in hedef})
                break
            if "aralıkta dönem yok" in cikti:
                bulunan = []
                break
            if deneme < 2:
                print("TBB Veri Sistemi'ne ulaşılamadı (deneme 1/2); 60 sn sonra yeniden")
                time.sleep(60)
        else:
            # TBB bazı GitHub sunucularının IP adreslerinden gelen bağlantıyı zaman zaman yanıtsız bırakıyor; aynı
            # sunucudan yeniden denemek işe yaramıyor. Kontrol her gün çalıştığı için yarın başka sunucudan denenir.
            print("::warning title=TBB::TBB Veri Sistemi'ne ulaşılamadı (bağlantı zaman aşımı); yarın yeniden denenecek")
            ozet("TBB Veri Sistemi'ne ulaşılamadı (bağlantı zaman aşımı); kontrol yarın yeniden yapılacak.")
            cikti_yaz(yeni="false")
            return

    if bulunan:
        donem = ", ".join(f"{b[:4]}-{b[4:]}" for b in bulunan)
        ozet(f"TBB {donem} dönemini yayımladı → veri hattı başlatılıyor (TBB arşivine yalnız bu dönem eklenir).")
        cikti_yaz(yeni="true", donem=donem)
    else:
        ozet(f"TBB {', '.join(hedef)} dönemini henüz yayımlamadı; sitede KAP önizlemesi kalıyor.")
        cikti_yaz(yeni="false")


if __name__ == "__main__":
    main()

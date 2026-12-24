#!/usr/bin/env python3
"""
Her gün iki kontrol:
  1) TBB, PDF'ten (KAP raporlarından) okuduğumuz son çeyreği yayımladı mı?
  2) KAP'ta sitede olmayan yeni bir çeyreğin banka raporları yayımlandı mı?
Biri "evet" ise veri hattı başlatılır (yeni=true).

Sitedeki öteki dönemlerin bütün banka verisi zaten TBB'den alınmış durumda; TBB'de olmayan son çeyrek(ler)
KAP raporlarından okunup siteye önizleme olarak konuyor. Bu betik TBB'ye yalnız o çeyreği sorar:

  • Hedef dönem: sitede (docs/index.html) yalnız ilk 7 bankanın değeri olan, yani KAP'tan okunmuş dönem(ler).
    Öyle dönem yoksa TBB'deki son dönemden sonraki çeyrek (bittiyse ve KAP raporları yayımlanmış olabilecekse).
  • TBB o dönemi listeliyorsa "yeni=true" yazar (GitHub Actions çıktısı); iş akışı veri hattını başlatır,
    veri hattı da TBB arşivine yalnız bu dönemi ekler ve siteyi kurar.
  • KAP: sitedeki son dönemden sonra, bugüne göre biten çeyrek(ler) ve bankaları eksik önizleme dönemleri için 7
    bankanın KAP finansal tablo kaydına bakılır (listCompanyExcelMembers; dosya indirilmez). KAP'ta sitedekinden
    fazla banka varsa veri hattı raporları indirip okur ve siteye önizleme olarak koyar.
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


def site_verisi(html: Path) -> dict:
    h = html.read_text(encoding="utf-8")
    i = h.index("const DATA = ") + len("const DATA = ")
    return json.JSONDecoder().raw_decode(h, i)[0]


def site_donemleri(html: Path, D: dict | None = None) -> tuple[list[str], list[str]]:
    """(TBB dönemleri, KAP'tan okunmuş önizleme dönemleri) — solo verisine göre."""
    S = (D or site_verisi(html))["solo"]
    sinir = len(S["T7"]) + 3
    tbb, kap = [], []
    for p in S["periods"]:
        dolu = sum(x is not None for x in (S["A"]["v"].get(p) or {}).get("16018", []))
        (tbb if dolu > sinir else kap).append(p)
    return tbb, kap


def sitedeki_bankalar(D: dict, p: str, bankalar) -> set:
    """Sitede p döneminde toplam aktifi olan bankalar (kısa adlar)."""
    A = D["solo"]["A"]
    v = (A["v"].get(p) or {}).get("16018") or []
    return {b[2] for b in bankalar if b[4] in A["codes"] and A["codes"].index(b[4]) < len(v)
            and v[A["codes"].index(b[4])] is not None}


def kap_kontrol(D: dict, tum: list[str], kap_donem: list[str]) -> list[str]:
    """KAP'ta sitedekinden fazla banka raporu olan dönemler. Dönen: ['2026-12: Akbank, Garanti BBVA', ...]"""
    import banka_karsilastir as bk
    son = son_ceyrek()
    adaylar, q = [], sonraki(tum[-1]) if tum else son
    while q <= son:                                   # sitede olmayan, bitmiş çeyrekler
        adaylar.append(q)
        q = sonraki(q)
    adaylar += [p for p in kap_donem if len(sitedeki_bankalar(D, p, bk.BANKALAR)) < len(bk.BANKALAR)]
    out = []
    for p in sorted(set(adaylar)):
        yil, ay = int(p[:4]), int(p[5:])
        sitede = sitedeki_bankalar(D, p, bk.BANKALAR)
        yeni, hata = [], 0
        for b in bk.BANKALAR:
            if b[2] in sitede:
                continue
            try:
                meta = bk.js(bk.istek("GET", f"{bk.KAP_API}/financialTable/listCompanyExcelMembers/"
                                             f"{bk.oid_bul(b)}/{yil}/{ay // 3}"))
                if meta:
                    yeni.append(b[2])
            except Exception as e:                    # noqa: BLE001
                hata += 1
                print(f"  KAP {p} {b[2]}: sorgulanamadı ({str(e)[:80]})")
        print(f"KAP {p}: sitede {len(sitede)} banka; KAP'ta yeni yayımlanan: {', '.join(yeni) or '—'}"
              + (f" ({hata} banka sorgulanamadı)" if hata else ""))
        if hata == len(bk.BANKALAR) - len(sitede) and hata:
            print("::warning title=KAP::KAP'a ulaşılamadı; yarın yeniden denenecek")
        if yeni:
            out.append(f"{p}: {', '.join(yeni)}")
    return out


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

    D = site_verisi(Path(a.site))
    tbb, kap = site_donemleri(Path(a.site), D)
    tum = sorted(set(tbb) | set(kap))
    print(f"Sitedeki son dönem: {tum[-1] if tum else '—'}; TBB'deki son dönem: {tbb[-1] if tbb else '—'}; "
          f"KAP'tan okunan (önizleme) dönem(ler): {', '.join(kap) or '—'}; bugüne göre son çeyrek: {son_ceyrek()}")

    # 2) KAP: yeni çeyreğin raporları (TBB'den önce bakılır; TBB'ye ulaşılamasa da sonuç kaybolmasın)
    kap_yeni = []
    try:
        kap_yeni = kap_kontrol(D, tum, kap)
    except Exception as e:                            # noqa: BLE001
        print(f"::warning title=KAP::KAP kontrolü yapılamadı ({str(e)[:120]})")
    if kap_yeni:
        ozet("KAP'ta yeni banka raporları: " + "; ".join(kap_yeni) + " → veri hattı raporları indirip önizlemeye ekleyecek.")
    else:
        ozet("KAP'ta sitede olmayan yeni banka raporu yok.")

    # 1) TBB: KAP'tan okunan son çeyrek yayımlandı mı
    hedef = kap or ([sonraki(tbb[-1])] if tbb and sonraki(tbb[-1]) <= son_ceyrek() else [])
    if not hedef:
        ozet("TBB'ye sorulacak dönem yok (bütün dönemler TBB'de).")
        cikti_yaz(yeni="true" if kap_yeni else "false", donem="KAP " + "; ".join(kap_yeni))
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
            cikti_yaz(yeni="true" if kap_yeni else "false", donem="KAP " + "; ".join(kap_yeni))
            return

    neden = []
    if bulunan:
        donem = ", ".join(f"{b[:4]}-{b[4:]}" for b in bulunan)
        ozet(f"TBB {donem} dönemini yayımladı → veri hattı TBB arşivine yalnız bu dönemi ekleyecek.")
        neden.append(f"TBB {donem}")
    else:
        ozet(f"TBB {', '.join(hedef)} dönemini henüz yayımlamadı; sitede KAP önizlemesi kalıyor.")
    if kap_yeni:
        neden.append("KAP " + "; ".join(kap_yeni))
    cikti_yaz(yeni="true" if neden else "false", donem=" | ".join(neden))


if __name__ == "__main__":
    main()

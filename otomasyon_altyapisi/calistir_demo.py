# -*- coding: utf-8 -*-
"""
BİM e-Fatura Otomasyonu — Uçtan Uca Demo ve Doğrulama Testi
"""

import datetime as dt
import shutil
import xml.etree.ElementTree as ET
from decimal import Decimal
from pathlib import Path

from bim_fatura_motoru import BimFaturaMotoru, NS_CAC, NS_CBC, NS_INVOICE


def dogrula_ubl_xml(xml_path: Path, beklenen_siparis_no: str, beklenen_siparis_tarihi: str, beklenen_bolge: str) -> None:
    tree = ET.parse(xml_path)
    root = tree.getroot()
    assert root.tag == f"{{{NS_INVOICE}}}Invoice", "Kök element Invoice değil"

    # 1. XSD Eleman Sırası Doğrulaması (OrderReference, Note, PaymentTerms, TaxTotal, LegalMonetaryTotal, InvoiceLine)
    tags = [child.tag.split("}")[-1] for child in root]
    sirali_kritik = [
        "UBLVersionID",
        "CustomizationID",
        "ProfileID",
        "ID",
        "UUID",
        "IssueDate",
        "InvoiceTypeCode",
        "Note",
        "DocumentCurrencyCode",
        "LineCountNumeric",
        "OrderReference",
        "AccountingSupplierParty",
        "AccountingCustomerParty",
        "PaymentTerms",
        "TaxTotal",
        "LegalMonetaryTotal",
        "InvoiceLine",
    ]
    indeksler = [tags.index(t) for t in sirali_kritik]
    assert indeksler == sorted(indeksler), f"UBL-TR XSD eleman sırası bozuk: {list(zip(sirali_kritik, indeksler))}"

    # 2. OrderReference doğrulaması
    order_ref = root.find(f"{{{NS_CAC}}}OrderReference")
    assert order_ref is not None, "cac:OrderReference eksik"
    oid = order_ref.findtext(f"{{{NS_CBC}}}ID")
    odate = order_ref.findtext(f"{{{NS_CBC}}}IssueDate")
    assert oid == beklenen_siparis_no, f"OrderReference ID uyuşmadı: {oid}"
    assert odate == beklenen_siparis_tarihi, f"OrderReference IssueDate uyuşmadı: {odate}"

    # 3. BİM *bölge_kodu* ve 60 Gün Vade notları doğrulaması
    notlar = [n.text or "" for n in root.findall(f"{{{NS_CBC}}}Note")]
    assert f"*{beklenen_bolge}*" in notlar, f"*{beklenen_bolge}* notu eksik: {notlar}"
    assert any("60 Gün Vade" in n for n in notlar), "60 Gün Vade notu eksik"


def main() -> None:
    base = Path(__file__).resolve().parent
    cikti = base / "cikti"
    db_path = base / "data" / "islenen_siparisler.db"

    # Temiz demo çalıştırması için önceki demo çıktılarını sıfırla
    if cikti.exists():
        shutil.rmtree(cikti)
    if db_path.exists():
        db_path.unlink()

    motor = BimFaturaMotoru(
        config_path=base / "config.json",
        db_path=db_path,
        cikti_dizini=cikti,
    )

    siparisler = motor.csv_siparisleri_oku(base / "ornek_siparisler.csv")
    referans_tarih = dt.date(2026, 12, 27)

    print("=" * 72)
    print("1. ÇALIŞTIRMA — BİM SİPARİŞ PARTİSİ İŞLENİYOR (Referans Tarih: 2026-12-27)")
    print("=" * 72)
    sonuclar = motor.partiyi_isle(siparisler, referans_tarih=referans_tarih)
    for s in sonuclar:
        print(f"[{s.durum:<20}] {s.siparis_no} | {s.musteri_ad_soyad:<15} | Toplam: {s.genel_toplam:>10} TL | {s.mesaj}")

    # Beklenen sonuç kontrolleri
    durumlar = {s.siparis_no: s for s in sonuclar}
    assert durumlar["BIM-2026-9545001"].durum == "TASLAK_OLUSTURULDU"
    assert durumlar["BIM-2026-9545001"].genel_toplam == Decimal("8250.00")
    assert durumlar["BIM-2026-9545002"].durum == "TASLAK_OLUSTURULDU"
    assert durumlar["BIM-2026-9545002"].genel_toplam == Decimal("17600.00")  # 2 ürün tek sipariş = 1 fatura
    assert durumlar["BIM-2026-9545003"].durum == "BEKLEMEDE"  # 1 gün geçmiş < 3 gün
    assert durumlar["BIM-2026-9545004"].durum == "ATLANDI_IPTAL"  # İptal sipariş
    assert durumlar["BIM-2026-9545005"].durum == "HATALI"  # Eksik TCKN -> izole edildi, sistem kilitlenmedi

    # UBL-TR XML doğrulamaları
    dogrula_ubl_xml(Path(durumlar["BIM-2026-9545001"].xml_yolu), "BIM-2026-9545001", "2026-12-22", "9545")
    dogrula_ubl_xml(Path(durumlar["BIM-2026-9545002"].xml_yolu), "BIM-2026-9545002", "2026-12-23", "9545")

    print("\n" + "=" * 72)
    print("2. ÇALIŞTIRMA — MÜKERRER FATURA KORUMASI (IDEMPOTENCY) DOĞRULAMASI")
    print("=" * 72)
    ikinci_sonuc = motor.partiyi_isle(
        siparisler,
        referans_tarih=referans_tarih,
        rapor_adi="muhasebe_ozet_raporu_mukerrer_testi.csv",
    )
    ikinci_durumlar = {s.siparis_no: s for s in ikinci_sonuc}
    assert ikinci_durumlar["BIM-2026-9545001"].durum == "MUKERRER_ENGELLENDI"
    assert ikinci_durumlar["BIM-2026-9545002"].durum == "MUKERRER_ENGELLENDI"
    for s in ikinci_sonuc:
        print(f"[{s.durum:<20}] {s.siparis_no} | {s.mesaj}")

    print("\nTÜM DOĞRULAMALAR %100 BAŞARIYLA GEÇTİ!")
    print(f"Örnek XML       : {durumlar['BIM-2026-9545001'].xml_yolu}")
    print(f"Örnek ERP JSON  : {durumlar['BIM-2026-9545001'].payload_yolu}")
    print(f"Örnek HTML      : {durumlar['BIM-2026-9545001'].html_yolu}")
    print(f"Muhasebe Raporu : {cikti / 'muhasebe_ozet_raporu.csv'}")


if __name__ == "__main__":
    main()

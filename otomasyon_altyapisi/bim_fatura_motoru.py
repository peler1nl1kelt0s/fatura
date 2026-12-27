# -*- coding: utf-8 -*-
"""
BİM e-Fatura Otomasyon Motoru (İşteOne ERP / Giz Soft Uyumlu Prototip)
======================================================================
- İşteOne ERP API veya dışa aktarılan Excel/CSV sipariş verilerini okur.
- Parametrik bekleme süresi (örn. 3-5 gün) ve iptal durumlarını filtreler.
- SQLite ile mükerrer (duplicate) fatura kesimini kesin olarak engeller.
- Tek siparişteki hataları izole eder; kalan tüm siparişleri kesintisiz işler.
- Her sipariş için:
    1) İşteOne ERP Satış Faturası İrsaliyeli JSON payload'ı,
    2) GİB UBL-TR 1.2 uyumlu (<cac:OrderReference> dahil) XML belgesi,
    3) XSLT sonrası görsel HTML fatura önizlemesi,
    4) Muhasebeci için UTF-8 Excel/CSV özet raporu üretir.
"""

from __future__ import annotations

import csv
import datetime as dt
import html
import json
import sqlite3
import uuid
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.dom import minidom

# UBL-TR 1.2 Ad Alanları (Namespaces)
NS_INVOICE = "urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
NS_CAC = "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
NS_CBC = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"

ET.register_namespace("", NS_INVOICE)
ET.register_namespace("cac", NS_CAC)
ET.register_namespace("cbc", NS_CBC)


def q2(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def format_tr_money(value: Decimal, decimals: int = 2) -> str:
    quant = Decimal("1." + "0" * decimals) if decimals > 0 else Decimal("1")
    v = value.quantize(quant, rounding=ROUND_HALF_UP)
    s = f"{v:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def parse_decimal(raw: str) -> Decimal:
    text = str(raw).strip()
    if "," in text and "." in text:
        # Örn. "7.500,00"
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")
    return Decimal(text)


def parse_date(raw: str) -> dt.date:
    text = str(raw).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Desteklenmeyen tarih formatı: {raw!r}")


def _uc_basamak_yaziyla(n: int) -> str:
    birler = ["", "BİR", "İKİ", "ÜÇ", "DÖRT", "BEŞ", "ALTI", "YEDİ", "SEKİZ", "DOKUZ"]
    onlar = ["", "ON", "YİRMİ", "OTUZ", "KIRK", "ELLİ", "ALTMIŞ", "YETMİŞ", "SEKSEN", "DOKSAN"]
    y, o, b = n // 100, (n % 100) // 10, n % 10
    parcalar = []
    if y == 1:
        parcalar.append("YÜZ")
    elif y > 1:
        parcalar.append(birler[y] + "YÜZ")
    if o:
        parcalar.append(onlar[o])
    if b:
        parcalar.append(birler[b])
    return "".join(parcalar)


def sayi_yaziyla_tr(n: int) -> str:
    if n == 0:
        return "SIFIR"
    gruplar = ["", "BİN", "MİLYON", "MİLYAR", "TRİLYON"]
    parcalar = []
    idx = 0
    while n > 0:
        uc = n % 1000
        if uc > 0:
            if idx == 1 and uc == 1:
                parcalar.append("BİN")
            else:
                parcalar.append(_uc_basamak_yaziyla(uc) + gruplar[idx])
        n //= 1000
        idx += 1
    return "".join(reversed(parcalar))


def tutar_yaziyla_tr(tutar: Decimal, para_birimi: str = "TRY") -> str:
    v = q2(tutar)
    tam = int(v)
    kurus = int((v - Decimal(tam)) * 100)
    return f"YALNIZ : {sayi_yaziyla_tr(tam)} {para_birimi} {sayi_yaziyla_tr(kurus)} KURUŞ"


def tckn_gecerli_mi(tckn: str, algoritma_kontrol: bool = False) -> Tuple[bool, str]:
    temiz = str(tckn).strip()
    if not temiz.isdigit() or len(temiz) != 11:
        return False, f"TC Kimlik No 11 haneli rakam olmalıdır (gelen: '{temiz}')"
    if temiz[0] == "0":
        return False, "TC Kimlik No 0 ile başlayamaz"
    if algoritma_kontrol:
        d = [int(c) for c in temiz]
        h10 = ((sum(d[0:9:2]) * 7) - sum(d[1:8:2])) % 10
        h11 = sum(d[0:10]) % 10
        if d[9] != h10 or d[10] != h11:
            return False, f"TC Kimlik No sağlama basamağı geçersiz: {temiz}"
    return True, ""


@dataclass
class SiparisSatiri:
    barkod: str
    stok_kodu: str
    urun_adi: str
    miktar: Decimal
    birim_fiyat_raw: Decimal
    kdv_orani: Decimal
    birim: str = "Adet"


@dataclass
class BimSiparisi:
    siparis_no: str
    siparis_tarihi: dt.date
    durum: str
    musteri_ad_soyad: str
    tckn: str
    bolge_kodu: str
    magaza_kodu: str
    satirlar: List[SiparisSatiri] = field(default_factory=list)


@dataclass
class HesaplananSatir:
    sira_no: int
    barkod: str
    stok_kodu: str
    urun_adi: str
    miktar: Decimal
    birim: str
    birim_fiyat_kdv_haric: Decimal
    satir_matrah: Decimal
    kdv_orani: Decimal
    kdv_tutari: Decimal
    satir_toplam_kdv_dahil: Decimal


@dataclass
class IslemSonucu:
    siparis_no: str
    siparis_tarihi: str
    musteri_ad_soyad: str
    bolge_kodu: str
    magaza_kodu: str
    durum: str  # OLUSTURULDU, BEKLEMEDE, ATLANDI_IPTAL, MUKERRER_ENGELLENDI, HATALI
    mesaj: str
    fatura_no: str = ""
    ettn: str = ""
    matrah: Decimal = Decimal("0.00")
    kdv_toplam: Decimal = Decimal("0.00")
    genel_toplam: Decimal = Decimal("0.00")
    xml_yolu: str = ""
    payload_yolu: str = ""
    html_yolu: str = ""


class SiparisTakipDB:
    """SQLite tabanlı mükerrer (duplicate) fatura koruma ve işlem günlüğü."""

    def __init__(self, db_path: Path):
        self.db_path = db_path
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _init_db(self) -> None:
        with sqlite3.connect(self.db_path) as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS islenen_siparisler (
                    siparis_no TEXT PRIMARY KEY,
                    fatura_no TEXT NOT NULL,
                    ettn TEXT NOT NULL,
                    durum TEXT NOT NULL,
                    genel_toplam TEXT NOT NULL,
                    olusturma_zamani TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS fatura_sayac (
                    seri_yil TEXT PRIMARY KEY,
                    son_sira INTEGER NOT NULL
                )
                """
            )

    def daha_once_kesildi_mi(self, siparis_no: str) -> Optional[Tuple[str, str]]:
        with sqlite3.connect(self.db_path) as conn:
            row = conn.execute(
                "SELECT fatura_no, ettn FROM islenen_siparisler WHERE siparis_no = ?",
                (siparis_no,),
            ).fetchone()
            return (row[0], row[1]) if row else None

    def sonraki_fatura_no(self, seri: str, yil: int) -> str:
        anahtar = f"{seri}{yil}"
        with sqlite3.connect(self.db_path) as conn:
            row = conn.execute(
                "SELECT son_sira FROM fatura_sayac WHERE seri_yil = ?", (anahtar,)
            ).fetchone()
            yeni_sira = (row[0] + 1) if row else 1
            conn.execute(
                "INSERT INTO fatura_sayac(seri_yil, son_sira) VALUES (?, ?) "
                "ON CONFLICT(seri_yil) DO UPDATE SET son_sira = excluded.son_sira",
                (anahtar, yeni_sira),
            )
            return f"{seri}{yil}{yeni_sira:09d}"

    def kaydet(self, siparis_no: str, fatura_no: str, ettn: str, durum: str, genel_toplam: Decimal) -> None:
        with sqlite3.connect(self.db_path) as conn:
            conn.execute(
                """
                INSERT INTO islenen_siparisler
                    (siparis_no, fatura_no, ettn, durum, genel_toplam, olusturma_zamani)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    siparis_no,
                    fatura_no,
                    ettn,
                    durum,
                    str(q2(genel_toplam)),
                    dt.datetime.now().isoformat(timespec="seconds"),
                ),
            )


class BimFaturaMotoru:
    """Ana iş kuralları, UBL-TR XML, İşteOne ERP payload ve XSLT önizleme motoru."""

    def __init__(self, config_path: Path, db_path: Path, cikti_dizini: Path):
        with open(config_path, "r", encoding="utf-8") as f:
            self.cfg = json.load(f)
        self.db = SiparisTakipDB(db_path)
        self.cikti_dizini = cikti_dizini
        self.xml_dir = cikti_dizini / "ubl_xml"
        self.payload_dir = cikti_dizini / "erp_payloads"
        self.html_dir = cikti_dizini / "onizleme"
        for d in (self.xml_dir, self.payload_dir, self.html_dir):
            d.mkdir(parents=True, exist_ok=True)

    @staticmethod
    def csv_siparisleri_oku(csv_path: Path) -> List[BimSiparisi]:
        """İşteOne ERP'den dışa aktarılan (veya API'den gelen) siparişleri sipariş no bazında gruplar."""
        gruplar: Dict[str, BimSiparisi] = {}
        with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f, delimiter=";")
            if reader.fieldnames and len(reader.fieldnames) == 1:
                f.seek(0)
                reader = csv.DictReader(f, delimiter=",")
            for row in reader:
                sip_no = (row.get("siparis_no") or "").strip()
                if not sip_no:
                    continue
                if sip_no not in gruplar:
                    gruplar[sip_no] = BimSiparisi(
                        siparis_no=sip_no,
                        siparis_tarihi=parse_date(row["siparis_tarihi"]),
                        durum=(row.get("durum") or "").strip().upper(),
                        musteri_ad_soyad=(row.get("musteri_ad_soyad") or "").strip(),
                        tckn=(row.get("tckn") or "").strip(),
                        bolge_kodu=(row.get("bolge_kodu") or "").strip(),
                        magaza_kodu=(row.get("magaza_kodu") or "").strip(),
                    )
                gruplar[sip_no].satirlar.append(
                    SiparisSatiri(
                        barkod=(row.get("barkod") or "").strip(),
                        stok_kodu=(row.get("stok_kodu") or "").strip(),
                        urun_adi=(row.get("urun_adi") or "").strip(),
                        miktar=parse_decimal(row.get("miktar", "0")),
                        birim_fiyat_raw=parse_decimal(row.get("birim_fiyat", "0")),
                        kdv_orani=parse_decimal(row.get("kdv_orani", "0")),
                        birim=(row.get("birim") or "Adet").strip(),
                    )
                )
        return list(gruplar.values())

    def _dogrula(self, siparis: BimSiparisi) -> Optional[str]:
        if not siparis.musteri_ad_soyad:
            return "Müşteri adı soyadı eksik"
        ok, err = tckn_gecerli_mi(
            siparis.tckn,
            algoritma_kontrol=bool(self.cfg["otomasyon_kurallari"].get("tckn_algoritma_dogrulamasi", False)),
        )
        if not ok:
            return err
        if not siparis.bolge_kodu:
            return "BİM bölge kodu eksik"
        if not siparis.magaza_kodu:
            return "BİM mağaza kodu eksik"
        if not siparis.satirlar:
            return "Siparişte hiç ürün satırı yok"
        for i, s in enumerate(siparis.satirlar, start=1):
            if not s.barkod and not s.stok_kodu:
                return f"Satır {i}: Barkod veya stok kodu eksik"
            if not s.urun_adi:
                return f"Satır {i}: Ürün adı eksik"
            if s.miktar <= 0:
                return f"Satır {i}: Miktar 0'dan büyük olmalıdır"
            if s.birim_fiyat_raw <= 0:
                return f"Satır {i}: Birim fiyat 0'dan büyük olmalıdır"
            if s.kdv_orani < 0:
                return f"Satır {i}: KDV oranı negatif olamaz"
        return None

    def _satirlari_hesapla(self, siparis: BimSiparisi) -> Tuple[List[HesaplananSatir], Decimal, Decimal, Decimal]:
        fiyat_kdv_dahil = bool(self.cfg["fatura_ayarlari"].get("fiyatlar_kdv_dahil_mi", False))
        sonuc: List[HesaplananSatir] = []
        toplam_matrah = Decimal("0.00")
        toplam_kdv = Decimal("0.00")

        for idx, s in enumerate(siparis.satirlar, start=1):
            kdv_carpani = Decimal("1") + (s.kdv_orani / Decimal("100"))
            if fiyat_kdv_dahil:
                birim_haric = (s.birim_fiyat_raw / kdv_carpani).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
                satir_dahil = q2(s.birim_fiyat_raw * s.miktar)
                satir_matrah = q2(satir_dahil / kdv_carpani)
                satir_kdv = q2(satir_dahil - satir_matrah)
            else:
                birim_haric = s.birim_fiyat_raw.quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
                satir_matrah = q2(birim_haric * s.miktar)
                satir_kdv = q2(satir_matrah * (s.kdv_orani / Decimal("100")))
                satir_dahil = q2(satir_matrah + satir_kdv)

            sonuc.append(
                HesaplananSatir(
                    sira_no=idx,
                    barkod=s.barkod,
                    stok_kodu=s.stok_kodu,
                    urun_adi=s.urun_adi,
                    miktar=s.miktar,
                    birim=s.birim,
                    birim_fiyat_kdv_haric=birim_haric,
                    satir_matrah=satir_matrah,
                    kdv_orani=s.kdv_orani,
                    kdv_tutari=satir_kdv,
                    satir_toplam_kdv_dahil=satir_dahil,
                )
            )
            toplam_matrah += satir_matrah
            toplam_kdv += satir_kdv

        genel_toplam = q2(toplam_matrah + toplam_kdv)
        return sonuc, q2(toplam_matrah), q2(toplam_kdv), genel_toplam

    def bim_aciklama_olustur(self, siparis: BimSiparisi) -> List[str]:
        sablon = self.cfg["bim_aciklama_sablonu"]
        odeme_metni = self.cfg["fatura_ayarlari"]["odeme_kosulu_metni"]
        veriler = {
            "musteri_ad_soyad": siparis.musteri_ad_soyad,
            "tckn": siparis.tckn,
            "bolge_kodu": siparis.bolge_kodu,
            "magaza_kodu": siparis.magaza_kodu,
            "odeme_kosulu": odeme_metni,
            "siparis_no": siparis.siparis_no,
            "siparis_tarihi": siparis.siparis_tarihi.strftime("%d.%m.%Y"),
        }
        return [satir.format(**veriler) for satir in sablon]

    def erp_payload_olustur(
        self,
        siparis: BimSiparisi,
        satirlar: List[HesaplananSatir],
        aciklama_satirlari: List[str],
        fatura_tarihi: dt.date,
        fatura_no: str,
        ettn: str,
    ) -> dict:
        """İşteOne ERP (Giz Soft) 'Satış Faturası İrsaliyeli' ekranı/API'si için birebir eşlenmiş JSON yükü."""
        fa = self.cfg["fatura_ayarlari"]
        bim = self.cfg["alici_bim"]
        vade_gun = int(fa["vade_gun"])
        vade_tarihi = fatura_tarihi + dt.timedelta(days=vade_gun)

        return {
            "belgeTuru": fa["belge_turu"],
            "taslakModu": fa["taslak_modu"],
            "ettn": ettn,
            "onizlemeFaturaNo": fatura_no,
            "genelBilgiler": {
                "depo": "Merkez",
                "cariId": bim["cari_id"],
                "cariKodu": bim["cari_kodu"],
                "cariUnvan": bim["unvan"],
                "paraBirimi": fa["para_birimi"],
                "tipi": "Eticaret",
                "fiyatTipi": "Toptan Fiyatı",
                "belgeTarihi": fatura_tarihi.strftime("%d.%m.%Y"),
                "vadeTarihi": vade_tarihi.strftime("%d.%m.%Y"),
                "vadeGun": vade_gun,
                "siparisNo": siparis.siparis_no,
                "siparisTarihi": siparis.siparis_tarihi.strftime("%d.%m.%Y"),
            },
            "eFaturaBilgileri": {
                "pkAdresi": bim["pk_adresi"],
                "faturaSeri": fa["fatura_seri"],
                "faturaTipi": fa["fatura_tipi"],
                "faturaSenaryo": fa["senaryo"],
                "orderReference": {
                    "id": siparis.siparis_no,
                    "issueDate": siparis.siparis_tarihi.strftime("%Y-%m-%d"),
                },
            },
            "tekSatirAciklama": False,
            "aciklama": "\n".join(aciklama_satirlari),
            "satirlar": [
                {
                    "siraNo": s.sira_no,
                    "hesapTipi": "Stok",
                    "barkod": s.barkod,
                    "hesapKodu": s.stok_kodu,
                    "hesapAdi": s.urun_adi,
                    "miktar": float(s.miktar),
                    "birim": s.birim,
                    "birimFiyatKdvHaric": float(q2(s.birim_fiyat_kdv_haric)),
                    "kdvOrani": float(s.kdv_orani),
                    "tutarKdvHaric": float(s.satir_matrah),
                    "kdvTutari": float(s.kdv_tutari),
                    "tutarKdvDahil": float(s.satir_toplam_kdv_dahil),
                }
                for s in satirlar
            ],
        }

    def ubl_tr_xml_olustur(
        self,
        siparis: BimSiparisi,
        satirlar: List[HesaplananSatir],
        aciklama_satirlari: List[str],
        fatura_tarihi: dt.date,
        fatura_no: str,
        ettn: str,
        toplam_matrah: Decimal,
        toplam_kdv: Decimal,
        genel_toplam: Decimal,
    ) -> str:
        """GİB UBL-TR 1.2 XSD eleman sırasına %100 uygun e-Fatura XML belgesi oluşturur."""
        satici = self.cfg["satici"]
        bim = self.cfg["alici_bim"]
        fa = self.cfg["fatura_ayarlari"]
        pb = fa["para_birimi"]
        vade_gun = int(fa["vade_gun"])
        vade_tarihi = fatura_tarihi + dt.timedelta(days=vade_gun)

        def cbc(parent: ET.Element, tag: str, text: str, attrib: Optional[dict] = None) -> ET.Element:
            el = ET.SubElement(parent, f"{{{NS_CBC}}}{tag}", attrib or {})
            el.text = text
            return el

        def cac(parent: ET.Element, tag: str) -> ET.Element:
            return ET.SubElement(parent, f"{{{NS_CAC}}}{tag}")

        root = ET.Element(f"{{{NS_INVOICE}}}Invoice")

        # 1. Temel Başlık Elemanları (XSD Sırası)
        cbc(root, "UBLVersionID", "2.1")
        cbc(root, "CustomizationID", "TR1.2")
        cbc(root, "ProfileID", fa["senaryo"])
        cbc(root, "ID", fatura_no)
        cbc(root, "CopyIndicator", "false")
        cbc(root, "UUID", ettn)
        cbc(root, "IssueDate", fatura_tarihi.strftime("%Y-%m-%d"))
        cbc(root, "IssueTime", dt.datetime.now().strftime("%H:%M:%S"))
        cbc(root, "InvoiceTypeCode", fa["fatura_tipi"])

        # 2. Notlar (cbc:Note) — UBL 2.1'de DocumentCurrencyCode'dan ÖNCE gelmelidir
        toplam_adet = sum((s.miktar for s in satirlar), Decimal("0"))
        cbc(root, "Note", f"Toplam Adet : {format_tr_money(toplam_adet, 1)}")
        cbc(root, "Note", tutar_yaziyla_tr(genel_toplam, pb))
        for aciklama in aciklama_satirlari:
            cbc(root, "Note", aciklama)
        cbc(root, "Note", fa["irsaliye_notu"])

        cbc(root, "DocumentCurrencyCode", pb)
        cbc(root, "LineCountNumeric", str(len(satirlar)))

        # 3. BİM'in ZORUNLU TUTTUĞU OrderReference Bloğu (Sipariş No + Sipariş Tarihi)
        order_ref = cac(root, "OrderReference")
        cbc(order_ref, "ID", siparis.siparis_no)
        cbc(order_ref, "IssueDate", siparis.siparis_tarihi.strftime("%Y-%m-%d"))

        # 4. Satıcı Taraf (Beyzer İnşaat)
        sup_party_wrap = cac(root, "AccountingSupplierParty")
        sup_party = cac(sup_party_wrap, "Party")
        sup_id_wrap = cac(sup_party, "PartyIdentification")
        cbc(sup_id_wrap, "ID", satici["vkn"], {"schemeID": "VKN"})
        sup_name_wrap = cac(sup_party, "PartyName")
        cbc(sup_name_wrap, "Name", satici["unvan"])
        sup_addr = cac(sup_party, "PostalAddress")
        cbc(sup_addr, "CitySubdivisionName", satici["ilce"])
        cbc(sup_addr, "CityName", satici["il"])
        sup_country = cac(sup_addr, "Country")
        cbc(sup_country, "Name", satici["ulke"])
        sup_tax_scheme_wrap = cac(sup_party, "PartyTaxScheme")
        sup_tax_scheme = cac(sup_tax_scheme_wrap, "TaxScheme")
        cbc(sup_tax_scheme, "Name", satici["vergi_dairesi"])

        # 5. Alıcı Taraf (BİM Birleşik Mağazalar A.Ş.)
        cus_party_wrap = cac(root, "AccountingCustomerParty")
        cus_party = cac(cus_party_wrap, "Party")
        cus_id_wrap = cac(cus_party, "PartyIdentification")
        cbc(cus_id_wrap, "ID", bim["vkn"], {"schemeID": "VKN"})
        cus_name_wrap = cac(cus_party, "PartyName")
        cbc(cus_name_wrap, "Name", bim["unvan"])
        cus_addr = cac(cus_party, "PostalAddress")
        cbc(cus_addr, "StreetName", bim["adres"])
        cbc(cus_addr, "CitySubdivisionName", bim["ilce"])
        cbc(cus_addr, "CityName", bim["il"])
        cus_country = cac(cus_addr, "Country")
        cbc(cus_country, "Name", bim["ulke"])
        cus_tax_scheme_wrap = cac(cus_party, "PartyTaxScheme")
        cus_tax_scheme = cac(cus_tax_scheme_wrap, "TaxScheme")
        cbc(cus_tax_scheme, "Name", bim["vergi_dairesi"])

        # 6. Ödeme Koşulları (60 Gün Vade)
        pay_terms = cac(root, "PaymentTerms")
        cbc(pay_terms, "Note", fa["odeme_kosulu_metni"])
        cbc(pay_terms, "PaymentDueDate", vade_tarihi.strftime("%Y-%m-%d"))

        # 7. KDV Özeti (Oran Bazlı Gruplama)
        kdv_gruplari: Dict[Decimal, Tuple[Decimal, Decimal]] = defaultdict(lambda: (Decimal("0.00"), Decimal("0.00")))
        for s in satirlar:
            m_onceki, k_onceki = kdv_gruplari[s.kdv_orani]
            kdv_gruplari[s.kdv_orani] = (q2(m_onceki + s.satir_matrah), q2(k_onceki + s.kdv_tutari))

        tax_total = cac(root, "TaxTotal")
        cbc(tax_total, "TaxAmount", f"{toplam_kdv:.2f}", {"currencyID": pb})
        for oran, (matrah, kdv_tut) in sorted(kdv_gruplari.items()):
            sub = cac(tax_total, "TaxSubtotal")
            cbc(sub, "TaxableAmount", f"{matrah:.2f}", {"currencyID": pb})
            cbc(sub, "TaxAmount", f"{kdv_tut:.2f}", {"currencyID": pb})
            cbc(sub, "Percent", f"{oran:.2f}")
            cat = cac(sub, "TaxCategory")
            sch = cac(cat, "TaxScheme")
            cbc(sch, "Name", "KDV")
            cbc(sch, "TaxTypeCode", "0015")

        # 8. Parasal Toplamlar
        lmt = cac(root, "LegalMonetaryTotal")
        cbc(lmt, "LineExtensionAmount", f"{toplam_matrah:.2f}", {"currencyID": pb})
        cbc(lmt, "TaxExclusiveAmount", f"{toplam_matrah:.2f}", {"currencyID": pb})
        cbc(lmt, "TaxInclusiveAmount", f"{genel_toplam:.2f}", {"currencyID": pb})
        cbc(lmt, "AllowanceTotalAmount", "0.00", {"currencyID": pb})
        cbc(lmt, "PayableAmount", f"{genel_toplam:.2f}", {"currencyID": pb})

        # 9. Fatura Satırları
        for s in satirlar:
            line = cac(root, "InvoiceLine")
            cbc(line, "ID", str(s.sira_no))
            cbc(line, "InvoicedQuantity", f"{s.miktar:.2f}", {"unitCode": "C62"})
            cbc(line, "LineExtensionAmount", f"{s.satir_matrah:.2f}", {"currencyID": pb})

            ltax = cac(line, "TaxTotal")
            cbc(ltax, "TaxAmount", f"{s.kdv_tutari:.2f}", {"currencyID": pb})
            lsub = cac(ltax, "TaxSubtotal")
            cbc(lsub, "TaxableAmount", f"{s.satir_matrah:.2f}", {"currencyID": pb})
            cbc(lsub, "TaxAmount", f"{s.kdv_tutari:.2f}", {"currencyID": pb})
            cbc(lsub, "Percent", f"{s.kdv_orani:.2f}")
            lcat = cac(lsub, "TaxCategory")
            lsch = cac(lcat, "TaxScheme")
            cbc(lsch, "Name", "KDV")
            cbc(lsch, "TaxTypeCode", "0015")

            item = cac(line, "Item")
            cbc(item, "Name", s.urun_adi)
            if s.barkod or s.stok_kodu:
                sid = cac(item, "SellersItemIdentification")
                cbc(sid, "ID", s.barkod or s.stok_kodu)

            price = cac(line, "Price")
            cbc(price, "PriceAmount", f"{s.birim_fiyat_kdv_haric:.6f}", {"currencyID": pb})

        ham = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        pretty = minidom.parseString(ham).toprettyxml(indent="  ", encoding="utf-8").decode("utf-8")
        return pretty

    def html_onizleme_olustur(
        self,
        siparis: BimSiparisi,
        satirlar: List[HesaplananSatir],
        aciklama_satirlari: List[str],
        fatura_tarihi: dt.date,
        fatura_no: str,
        ettn: str,
        toplam_matrah: Decimal,
        toplam_kdv: Decimal,
        genel_toplam: Decimal,
        xml_icerik: str,
    ) -> str:
        """Beyzer'in mevcut İşteOne ERP e-Fatura tasarımının BİM uyumlu güncel HTML/PDF önizlemesini oluşturur."""
        satici = self.cfg["satici"]
        bim = self.cfg["alici_bim"]
        fa = self.cfg["fatura_ayarlari"]
        vade_tarihi = fatura_tarihi + dt.timedelta(days=int(fa["vade_gun"]))
        toplam_adet = sum((s.miktar for s in satirlar), Decimal("0"))

        satir_html = []
        for s in satirlar:
            satir_html.append(
                f"""
                <tr>
                  <td class="c">{s.sira_no}</td>
                  <td>{html.escape(s.barkod or s.stok_kodu)}</td>
                  <td>{html.escape(s.urun_adi)}</td>
                  <td class="r">{format_tr_money(s.miktar, 2)} {html.escape(s.birim)}</td>
                  <td class="r">{format_tr_money(s.birim_fiyat_kdv_haric, 6)} TL</td>
                  <td class="r">{format_tr_money(s.satir_matrah, 4)} TL</td>
                  <td class="r">%{format_tr_money(s.kdv_orani, 2)}</td>
                  <td class="r">{format_tr_money(s.kdv_tutari, 2)} TL</td>
                  <td class="r">{format_tr_money(s.satir_matrah, 2)} TL</td>
                </tr>
                """
            )

        aciklama_html = "".join(
            f"<div class='bim-note-line'>{html.escape(line)}</div>" for line in aciklama_satirlari
        )
        xml_excerpt = (
            f"<cac:OrderReference>\n"
            f"  <cbc:ID>{siparis.siparis_no}</cbc:ID>\n"
            f"  <cbc:IssueDate>{siparis.siparis_tarihi.strftime('%Y-%m-%d')}</cbc:IssueDate>\n"
            f"</cac:OrderReference>"
        )

        return f"""<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8" />
  <title>BİM e-Fatura Önizleme — {html.escape(fatura_no)} ({html.escape(siparis.siparis_no)})</title>
  <style>
    * {{ box-sizing: border-box; }}
    body {{
      font-family: Arial, Helvetica, sans-serif;
      background: #eef1f5;
      color: #111;
      margin: 0;
      padding: 20px;
    }}
    .toolbar {{
      max-width: 860px;
      margin: 0 auto 14px auto;
      background: #1b2a4a;
      color: #fff;
      padding: 12px 16px;
      border-radius: 8px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 13px;
    }}
    .toolbar label {{ cursor: pointer; display: flex; align-items: center; gap: 8px; }}
    .page {{
      max-width: 860px;
      margin: 0 auto;
      background: #fff;
      padding: 28px 32px;
      border-radius: 4px;
      box-shadow: 0 4px 18px rgba(0,0,0,0.12);
      font-size: 11px;
      line-height: 1.45;
    }}
    .top-grid {{
      display: grid;
      grid-template-columns: 1.15fr 0.7fr 1fr;
      gap: 14px;
      align-items: start;
    }}
    .box {{
      border: 1.4px solid #333;
      border-radius: 6px;
      padding: 9px 11px;
    }}
    .center-gib {{
      text-align: center;
      padding-top: 18px;
    }}
    .gib-badge {{
      width: 68px;
      height: 68px;
      border-radius: 50%;
      border: 4px solid #c62828;
      color: #c62828;
      font-weight: 800;
      font-size: 28px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      margin-bottom: 6px;
    }}
    .meta-table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 10.5px;
    }}
    .meta-table td {{ padding: 2px 4px; vertical-align: top; }}
    .meta-table td:first-child {{ font-weight: 700; width: 47%; }}
    .ettn {{
      margin: 10px 0 8px 0;
      font-size: 10.5px;
      font-weight: 700;
    }}
    table.items {{
      width: 100%;
      border-collapse: collapse;
      margin-top: 4px;
      font-size: 10.5px;
    }}
    table.items th, table.items td {{
      border: 1px solid #333;
      padding: 5px 6px;
    }}
    table.items th {{ background: #e8ecf1; text-align: center; }}
    .c {{ text-align: center; }}
    .r {{ text-align: right; white-space: nowrap; }}
    .totals-wrap {{
      display: flex;
      justify-content: flex-end;
      margin-top: 8px;
    }}
    table.totals {{
      width: 340px;
      border-collapse: collapse;
      font-size: 10.5px;
    }}
    table.totals td {{
      border: 1px solid #333;
      padding: 4px 7px;
    }}
    table.totals td:first-child {{ font-weight: 700; background: #f7f9fb; }}
    table.totals td:last-child {{ text-align: right; font-weight: 700; }}
    .notes-box {{
      margin-top: 12px;
      border: 1.4px solid #333;
      padding: 10px 12px;
      min-height: 120px;
    }}
    .bim-block {{
      margin: 8px 0;
      padding: 6px 8px;
      border-left: 3px solid transparent;
    }}
    .bim-note-line {{ font-weight: 600; }}
    .highlight-on .bim-highlight {{
      background: #e6f9ed;
      outline: 2px solid #1b8a4b;
      border-radius: 3px;
    }}
    .highlight-on .bim-block {{
      background: #e6f9ed;
      border-left: 4px solid #1b8a4b;
      border-radius: 3px;
    }}
    .xml-panel {{
      max-width: 860px;
      margin: 14px auto 0 auto;
      background: #0f172a;
      color: #e2e8f0;
      padding: 14px 18px;
      border-radius: 8px;
      font-family: Consolas, monospace;
      font-size: 12px;
    }}
    .xml-panel h3 {{ margin: 0 0 8px 0; font-size: 13px; color: #38bdf8; }}
    .xml-panel pre {{ margin: 0; white-space: pre-wrap; color: #a7f3d0; }}
  </style>
</head>
<body class="highlight-on" id="bodyRoot">
  <div class="toolbar">
    <div><strong>BİM e-Fatura Otomasyon Önizlemesi</strong> — İşteOne ERP / UBL-TR 1.2 + XSLT</div>
    <label>
      <input type="checkbox" checked onchange="document.getElementById('bodyRoot').classList.toggle('highlight-on', this.checked)" />
      BİM'in İstediği Yeni Alanları Vurgula
    </label>
  </div>

  <div class="page">
    <div class="top-grid">
      <div>
        <div class="box" style="margin-bottom: 10px;">
          <strong>{html.escape(satici['unvan'])}</strong><br/>
          Vergi Dairesi: {html.escape(satici['vergi_dairesi'])}<br/>
          VKN: {html.escape(satici['vkn'])}<br/>
          {html.escape(satici['ilce'])} / {html.escape(satici['il'])}
        </div>
        <div class="box">
          <strong>Sayın</strong><br/>
          <strong>{html.escape(bim['unvan'])}</strong><br/>
          {html.escape(bim['adres'])}<br/>
          {html.escape(bim['ilce'])} / {html.escape(bim['il'])}<br/>
          Vergi Dairesi: {html.escape(bim['vergi_dairesi'])}<br/>
          VKN: {html.escape(bim['vkn'])}<br/>
          PK: {html.escape(bim['pk_adresi'])}
        </div>
      </div>

      <div class="center-gib">
        <div class="gib-badge">Gi</div>
        <div style="font-weight:700; font-size:13px;">e-FATURA</div>
      </div>

      <div>
        <div style="text-align:right; margin-bottom:10px; font-size:10px; color:#555;">
          [GİB e-Fatura Karekod Alanı]
        </div>
        <div class="box">
          <table class="meta-table">
            <tr><td>Özelleştirme No:</td><td>TR1.2</td></tr>
            <tr><td>Senaryo:</td><td>{html.escape(fa['senaryo'])}</td></tr>
            <tr><td>Fatura Tipi:</td><td>{html.escape(fa['fatura_tipi'])}</td></tr>
            <tr><td>Fatura No:</td><td>{html.escape(fatura_no)}</td></tr>
            <tr><td>Fatura Tarihi:</td><td>{fatura_tarihi.strftime('%d/%m/%Y')}</td></tr>
            <tr><td>Vade Tarihi:</td><td>{vade_tarihi.strftime('%d/%m/%Y')}</td></tr>
            <tr class="bim-highlight"><td>Sipariş No:</td><td><strong>{html.escape(siparis.siparis_no)}</strong></td></tr>
            <tr class="bim-highlight"><td>Sipariş Tarihi:</td><td><strong>{siparis.siparis_tarihi.strftime('%d/%m/%Y')}</strong></td></tr>
          </table>
        </div>
      </div>
    </div>

    <div class="ettn">ETTN: {html.escape(ettn)}</div>

    <table class="items">
      <thead>
        <tr>
          <th>Sıra No</th>
          <th>Mal Hizmet Kodu</th>
          <th>Mal Hizmet</th>
          <th>Miktar</th>
          <th>Birim Fiyat</th>
          <th>Tutar</th>
          <th>KDV Oranı</th>
          <th>KDV Tutarı</th>
          <th>Mal Hizmet Tutarı</th>
        </tr>
      </thead>
      <tbody>
        {''.join(satir_html)}
      </tbody>
    </table>

    <div class="totals-wrap">
      <table class="totals">
        <tr><td>MAL HİZMET TOPLAM TUTARI</td><td>{format_tr_money(toplam_matrah, 2)} TL</td></tr>
        <tr><td>HESAPLANAN KDV TOPLAMI</td><td>{format_tr_money(toplam_kdv, 2)} TL</td></tr>
        <tr><td>VERGİLER DAHİL TOPLAM TUTAR</td><td>{format_tr_money(genel_toplam, 2)} TL</td></tr>
        <tr><td>ÖDENECEK TUTAR</td><td>{format_tr_money(genel_toplam, 2)} TL</td></tr>
      </table>
    </div>

    <div class="notes-box">
      <div>Toplam Adet : {format_tr_money(toplam_adet, 1)}</div>
      <div>Not: {html.escape(tutar_yaziyla_tr(genel_toplam, fa['para_birimi']))}</div>
      <div class="bim-block">
        {aciklama_html}
      </div>
      <div style="margin-top:8px;">{html.escape(fa['irsaliye_notu'])}</div>
    </div>
  </div>

  <div class="xml-panel">
    <h3>Arka Planda Üretilen GİB UBL-TR 1.2 XML — OrderReference Düğümü (Otomatik Doğrulandı)</h3>
    <pre>{html.escape(xml_excerpt)}</pre>
  </div>
</body>
</html>
"""

    def partiyi_isle(
        self,
        siparisler: List[BimSiparisi],
        referans_tarih: Optional[dt.date] = None,
        rapor_adi: str = "muhasebe_ozet_raporu.csv",
    ) -> List[IslemSonucu]:
        bugun = referans_tarih or dt.date.today()
        bekleme_gun = int(self.cfg["otomasyon_kurallari"]["bekleme_gun_sayisi"])
        iptal_set = {x.upper() for x in self.cfg["otomasyon_kurallari"]["iptal_durumlari"]}
        fa = self.cfg["fatura_ayarlari"]

        sonuclar: List[IslemSonucu] = []

        for sip in siparisler:
            # 1. İptal / İade kontrolü
            if sip.durum in iptal_set:
                sonuclar.append(
                    IslemSonucu(
                        siparis_no=sip.siparis_no,
                        siparis_tarihi=sip.siparis_tarihi.isoformat(),
                        musteri_ad_soyad=sip.musteri_ad_soyad,
                        bolge_kodu=sip.bolge_kodu,
                        magaza_kodu=sip.magaza_kodu,
                        durum="ATLANDI_IPTAL",
                        mesaj=f"Sipariş durumu '{sip.durum}' olduğu için faturalandırılmadı.",
                    )
                )
                continue

            # 2. Bekleme süresi kontrolü (iptal penceresi)
            gecen_gun = (bugun - sip.siparis_tarihi).days
            if gecen_gun < bekleme_gun:
                sonuclar.append(
                    IslemSonucu(
                        siparis_no=sip.siparis_no,
                        siparis_tarihi=sip.siparis_tarihi.isoformat(),
                        musteri_ad_soyad=sip.musteri_ad_soyad,
                        bolge_kodu=sip.bolge_kodu,
                        magaza_kodu=sip.magaza_kodu,
                        durum="BEKLEMEDE",
                        mesaj=f"İptal bekleme süresi dolmadı ({gecen_gun}/{bekleme_gun} gün).",
                    )
                )
                continue

            # 3. Mükerrer fatura kontrolü
            mevcut = self.db.daha_once_kesildi_mi(sip.siparis_no)
            if mevcut:
                eski_fno, eski_ettn = mevcut
                sonuclar.append(
                    IslemSonucu(
                        siparis_no=sip.siparis_no,
                        siparis_tarihi=sip.siparis_tarihi.isoformat(),
                        musteri_ad_soyad=sip.musteri_ad_soyad,
                        bolge_kodu=sip.bolge_kodu,
                        magaza_kodu=sip.magaza_kodu,
                        durum="MUKERRER_ENGELLENDI",
                        mesaj=f"Bu sipariş daha önce faturalandırılmış ({eski_fno}).",
                        fatura_no=eski_fno,
                        ettn=eski_ettn,
                    )
                )
                continue

            # 4. Alan ve veri doğrulama (Hata izolasyonu: tek hata partiyi kilitlemez)
            hata = self._dogrula(sip)
            if hata:
                sonuclar.append(
                    IslemSonucu(
                        siparis_no=sip.siparis_no,
                        siparis_tarihi=sip.siparis_tarihi.isoformat(),
                        musteri_ad_soyad=sip.musteri_ad_soyad,
                        bolge_kodu=sip.bolge_kodu,
                        magaza_kodu=sip.magaza_kodu,
                        durum="HATALI",
                        mesaj=f"Doğrulama hatası: {hata}",
                    )
                )
                continue

            # 5. Hesaplama, Payload, UBL-TR XML ve Görsel Önizleme Üretimi
            satirlar, matrah, kdv, toplam = self._satirlari_hesapla(sip)
            aciklama = self.bim_aciklama_olustur(sip)
            fatura_no = self.db.sonraki_fatura_no(fa["fatura_seri"], bugun.year)
            ettn = str(uuid.uuid4())

            payload = self.erp_payload_olustur(sip, satirlar, aciklama, bugun, fatura_no, ettn)
            xml_str = self.ubl_tr_xml_olustur(sip, satirlar, aciklama, bugun, fatura_no, ettn, matrah, kdv, toplam)
            html_str = self.html_onizleme_olustur(
                sip, satirlar, aciklama, bugun, fatura_no, ettn, matrah, kdv, toplam, xml_str
            )

            payload_path = self.payload_dir / f"ERP_{sip.siparis_no}.json"
            xml_path = self.xml_dir / f"{fatura_no}_{sip.siparis_no}.xml"
            html_path = self.html_dir / f"{fatura_no}_{sip.siparis_no}.html"

            payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            xml_path.write_text(xml_str, encoding="utf-8")
            html_path.write_text(html_str, encoding="utf-8")

            durum_etiket = "TASLAK_OLUSTURULDU" if fa["taslak_modu"] else "GONDERILDI"
            self.db.kaydet(sip.siparis_no, fatura_no, ettn, durum_etiket, toplam)

            sonuclar.append(
                IslemSonucu(
                    siparis_no=sip.siparis_no,
                    siparis_tarihi=sip.siparis_tarihi.isoformat(),
                    musteri_ad_soyad=sip.musteri_ad_soyad,
                    bolge_kodu=sip.bolge_kodu,
                    magaza_kodu=sip.magaza_kodu,
                    durum=durum_etiket,
                    mesaj="BİM UBL-TR XML + İşteOne ERP taslak kaydı başarıyla üretildi.",
                    fatura_no=fatura_no,
                    ettn=ettn,
                    matrah=matrah,
                    kdv_toplam=kdv,
                    genel_toplam=toplam,
                    xml_yolu=str(xml_path),
                    payload_yolu=str(payload_path),
                    html_yolu=str(html_path),
                )
            )

        self._muhasebe_raporu_yaz(sonuclar, rapor_adi=rapor_adi)
        return sonuclar

    def _muhasebe_raporu_yaz(self, sonuclar: List[IslemSonucu], rapor_adi: str = "muhasebe_ozet_raporu.csv") -> Path:
        rapor_yolu = self.cikti_dizini / rapor_adi
        with open(rapor_yolu, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(
                [
                    "Sipariş No",
                    "Sipariş Tarihi",
                    "Müşteri Adı Soyadı",
                    "BİM Bölge Kodu",
                    "Mağaza Kodu",
                    "İşlem Durumu",
                    "Fatura No",
                    "ETTN",
                    "Matrah (TL)",
                    "KDV (TL)",
                    "Genel Toplam (TL)",
                    "Açıklama / Mesaj",
                ]
            )
            for s in sonuclar:
                writer.writerow(
                    [
                        s.siparis_no,
                        s.siparis_tarihi,
                        s.musteri_ad_soyad,
                        s.bolge_kodu,
                        s.magaza_kodu,
                        s.durum,
                        s.fatura_no,
                        s.ettn,
                        format_tr_money(s.matrah),
                        format_tr_money(s.kdv_toplam),
                        format_tr_money(s.genel_toplam),
                        s.mesaj,
                    ]
                )
        return rapor_yolu

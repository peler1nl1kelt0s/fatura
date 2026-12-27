<?xml version="1.0" encoding="UTF-8"?>
<!--
  BİM e-Fatura XSLT Şablon Yaması (İşteOne ERP / Giz Soft UBL-TR 1.2)
  ===================================================================
  Amaç:
    Mevcut e-Fatura XSLT şablonunun sağ üst fatura bilgi tablosuna
    (Fatura No ve Fatura Tarihi satırlarının hemen altına)
    UBL-TR XML içindeki <cac:OrderReference> düğümünden okunan
    "Sipariş No" ve "Sipariş Tarihi" satırlarını eklemek.

  Kullanım:
    1. İşteOne ERP (veya bağlı özel entegratör) panelinden mevcut aktif .xslt dosyasını indirin.
    2. Sağ üstteki bilgi tablosunda "Fatura Tarihi" satırının (</tr>) hemen sonrasına
       aşağıdaki xsl:if bloklarını ekleyin.
    3. Bir test faturasının XML'i ile tarayıcıda/önizlemede doğrulayıp sisteme yükleyin.
-->
<xsl:stylesheet version="1.0"
  xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
  xmlns:n1="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
  xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
  xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"
  exclude-result-prefixes="n1 cac cbc">

  <!--
    MEVCUT XSLT'DEKİ SAĞ ÜST BİLGİ TABLOSU İÇİNE EKLENECEK PARÇA
    (Özelleştirme No, Senaryo, Fatura Tipi, Fatura No, Fatura Tarihi satırlarının altına):
  -->
  <xsl:template name="bim-order-reference-rows">
    <!-- Sipariş Numarası (cac:OrderReference/cbc:ID) -->
    <xsl:if test="normalize-space(/n1:Invoice/cac:OrderReference/cbc:ID) != ''">
      <tr>
        <td align="left" style="font-weight:bold; padding:2px 6px;">Sipariş No:</td>
        <td align="left" style="padding:2px 6px;">
          <xsl:value-of select="/n1:Invoice/cac:OrderReference/cbc:ID"/>
        </td>
      </tr>
    </xsl:if>

    <!-- Sipariş Tarihi (cac:OrderReference/cbc:IssueDate -> YYYY-AA-GG değerini GG/AA/YYYY formatlar) -->
    <xsl:if test="normalize-space(/n1:Invoice/cac:OrderReference/cbc:IssueDate) != ''">
      <xsl:variable name="sipTarih" select="normalize-space(/n1:Invoice/cac:OrderReference/cbc:IssueDate)"/>
      <tr>
        <td align="left" style="font-weight:bold; padding:2px 6px;">Sipariş Tarihi:</td>
        <td align="left" style="padding:2px 6px;">
          <xsl:choose>
            <xsl:when test="string-length($sipTarih) = 10 and substring($sipTarih, 5, 1) = '-'">
              <xsl:value-of select="concat(substring($sipTarih, 9, 2), '/', substring($sipTarih, 6, 2), '/', substring($sipTarih, 1, 4))"/>
            </xsl:when>
            <xsl:otherwise>
              <xsl:value-of select="$sipTarih"/>
            </xsl:otherwise>
          </xsl:choose>
        </td>
      </tr>
    </xsl:if>
  </xsl:template>

</xsl:stylesheet>

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Günlük Puantaj Cetveli - Otomatik Aylık PDF Oluşturucu
Kullanım: python puantaj_yazdir.py
"""

import calendar, os, sys
from datetime import date

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Image
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
except ImportError:
    print("Hata: pip install reportlab")
    sys.exit(1)

# ── Font (Türkçe karakter desteği) ──────────────────────────
FONT_N = "DVSans"
FONT_B = "DVSans-Bold"
for _ad, _yollar in {
    FONT_N: ["/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
             "C:/Windows/Fonts/arial.ttf", "/Library/Fonts/Arial.ttf"],
    FONT_B: ["/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
             "C:/Windows/Fonts/arialbd.ttf", "/Library/Fonts/Arial Bold.ttf"],
}.items():
    for _yol in _yollar:
        if os.path.exists(_yol):
            pdfmetrics.registerFont(TTFont(_ad, _yol))
            break

# ── Script klasörü & logo ────────────────────────────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOGO_YOLU = None
for _u in ["logo.jpg", "logo.png", "logo.jpeg", "lonca.jpg", "lonca.png"]:
    _p = os.path.join(SCRIPT_DIR, _u)
    if os.path.exists(_p):
        LOGO_YOLU = _p
        break

# ── Çalışan listesi ─────────────────────────────────────────
CALISANLAR = [
    {"no": 1,  "ad": "Halilcan BUDAN",           "gorev": "Teknik"},
    {"no": 2,  "ad": "Erdem Can BÜYÜKALOĞLU",    "gorev": "Teknik"},
    {"no": 3,  "ad": "Gökhan MALKOÇ",            "gorev": "Danışma"},
    {"no": 4,  "ad": "M.Şirin SÜLEYMANOĞLU",     "gorev": "Danışma"},
    {"no": 5,  "ad": "Selin TUNÇ",               "gorev": "Danışma"},
    {"no": 6,  "ad": "Abdulhalim KARĞI",         "gorev": "Danışma"},
    {"no": 7,  "ad": "Servet Ülgen",             "gorev": "Danışma"},
    {"no": 8,  "ad": "Umut YÜRÜK",               "gorev": "Danışma"},
    {"no": 9,  "ad": "Kasım OKKAN",              "gorev": "Temizlik"},
    {"no": 10, "ad": "Serhat TUNÇ",              "gorev": "Peyzaj"},
    {"no": 11, "ad": "Ahmet Çağatay DEMİR",      "gorev": "Peyzaj"},
    {"no": 12, "ad": "Serhat YILDIZ",            "gorev": "Danışma"},
    {"no": 13, "ad": "Serkan UYSAL",             "gorev": "Temizlik"},
]

MEDIUM = 1.5
THIN   = 0.5


def gun_pdf_olustur(gun, ay, yil, pdf_yolu, logo_yolu=None):
    tarih_str = f"{gun:02d}.{ay:02d}.{yil}"

    sayfa  = landscape(A4)
    L_MAR  = 1.0 * cm
    R_MAR  = 1.0 * cm
    T_MAR  = 0.8 * cm
    B_MAR  = 0.8 * cm

    # ReportLab frame görünür alanı, kenardaki kalın çizgiler için ek 12pt boşluk gerektirebilir.
    KURTARMA = 12.0
    alan_w = sayfa[0] - L_MAR - R_MAR - KURTARMA
    alan_h = sayfa[1] - T_MAR - B_MAR - KURTARMA

    doc = SimpleDocTemplate(
        pdf_yolu, pagesize=sayfa,
        leftMargin=L_MAR, rightMargin=R_MAR,
        topMargin=T_MAR,  bottomMargin=B_MAR,
    )

    # Sütun genişlikleri (Excel oranları)
    ex = [7.86, 33.57, 14.14, 17.71, 26.57, 20.57, 26.86]
    col_w = [alan_w * g / sum(ex) for g in ex]

    # Satır yükseklikleri — TÜM tablo tek nesne olduğundan
    # aralarında hiç boşluk kalmaz; alan_h'ı satırlara tam böleriz.
    BASLIK_H = 41.25
    HEADER_H = 23.25
    n = len(CALISANLAR)

    # Tablo çizgileri ve pixel kaymaları için güvenlik payı
    GUVENLIK_BOSLUK = 2.0
    VERI_H = max(20.0, (alan_h - BASLIK_H - HEADER_H - GUVENLIK_BOSLUK) / n)

    # Stiller
    def ps(font, size, align=TA_CENTER):
        return ParagraphStyle('_', fontName=font, fontSize=size,
                              alignment=align, leading=size * 1.25)

    s_bas  = ps(FONT_B, 16)
    s_tar  = ps(FONT_B, 12, TA_RIGHT)
    s_hdr  = ps(FONT_B, 11)
    s_no   = ps(FONT_N, 11)
    s_ad   = ps(FONT_N, 11, TA_LEFT)
    s_gov  = ps(FONT_N, 11)

    # Logo
    if logo_yolu and os.path.exists(logo_yolu):
        logo_h = Image(logo_yolu)
        max_w = min(col_w[0], alan_w * 0.2)
        max_h = BASLIK_H * 0.7
        try:
            logo_h._restrictSize(max_w, max_h)
        except Exception:
            logo_h.drawWidth = max_w
            logo_h.drawHeight = max_h
    else:
        logo_h = Paragraph("", s_bas)

    # ── TEK TABLO ────────────────────────────────────────────
    # Satır 0: başlık  (logo | SPAN(1-4)=başlık | SPAN(5-6)=tarih)
    # Satır 1: sütun başlıkları
    # Satır 2..n+1: çalışanlar
    data = []
    rh   = []

    # Satır 0
    data.append([
        logo_h,
        Paragraph("GÜNLÜK PUANTAJ CETVELİ", s_bas),
        "", "", "",                                      # span dolgu
        Paragraph(f"TARİH:  {tarih_str}", s_tar),
        "",                                              # span dolgu
    ])
    rh.append(BASLIK_H)

    # Satır 1
    data.append([
        Paragraph("S.NO",         s_hdr),
        Paragraph("ADI SOYADI",   s_hdr),
        Paragraph("GÖREVİ",       s_hdr),
        Paragraph("GİRİŞ SAATİ",  s_hdr),
        Paragraph("İMZA",         s_hdr),
        Paragraph("ÇIKIŞ SAATİ",  s_hdr),
        Paragraph("İMZA",         s_hdr),
    ])
    rh.append(HEADER_H)

    # Satır 2+
    for c in CALISANLAR:
        data.append([
            Paragraph(str(c["no"]), s_no),
            Paragraph(c["ad"],      s_ad),
            Paragraph(c["gorev"],   s_gov),
            "", "", "", "",
        ])
        rh.append(VERI_H)

    tablo = Table(data, colWidths=col_w, rowHeights=rh)

    L = len(data) - 1   # son satır indeksi

    tablo.setStyle(TableStyle([
        # SPAN'lar
        ('SPAN', (1, 0), (4, 0)),
        ('SPAN', (5, 0), (6, 0)),

        # Genel hizalama
        ('VALIGN',       (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN',        (1, 0), (4, 0),   'CENTER'),
        ('ALIGN',        (5, 0), (6, 0),   'RIGHT'),
        ('RIGHTPADDING', (5, 0), (6, 0),   6),
        ('ALIGN',        (0, 1), (-1, 1),  'CENTER'),
        ('LEFTPADDING',  (1, 2), (1, -1),  4),

        # Tüm dış çerçeve: medium
        ('BOX', (0, 0), (-1, -1), MEDIUM, colors.black),

        # Başlık satırı alt çizgisi: medium
        ('LINEBELOW', (0, 0), (-1, 0), MEDIUM, colors.black),

        # Header satırı alt çizgisi: medium
        ('LINEBELOW', (0, 1), (-1, 1), MEDIUM, colors.black),

        # Veri satırları arası: thin
        ('INNERGRID', (0, 2), (-1, -1), THIN, colors.black),

        # Dikey çizgiler — başlık satırı
        ('LINEAFTER', (0, 0), (0, 0), MEDIUM, colors.black),   # logo | başlık
        ('LINEAFTER', (4, 0), (4, 0), MEDIUM, colors.black),   # başlık | tarih

        # Dikey çizgiler — header satırı
        ('LINEAFTER', (0, 1), (0, 1), MEDIUM, colors.black),
        ('LINEAFTER', (1, 1), (1, 1), MEDIUM, colors.black),
        ('LINEAFTER', (2, 1), (2, 1), MEDIUM, colors.black),
        ('LINEAFTER', (3, 1), (3, 1), MEDIUM, colors.black),
        ('LINEAFTER', (4, 1), (4, 1), MEDIUM, colors.black),
        ('LINEAFTER', (5, 1), (5, 1), MEDIUM, colors.black),

        # Tablonun sayfada bölünüp taşmasını engelle
        ('NOSPLIT', (0, 0), (-1, -1)),

        # Dikey çizgiler — veri satırları
        ('LINEAFTER', (0, 2), (0, -1), MEDIUM, colors.black),
        ('LINEAFTER', (1, 2), (1, -1), MEDIUM, colors.black),
        ('LINEAFTER', (2, 2), (2, -1), MEDIUM, colors.black),
        ('LINEAFTER', (3, 2), (3, -1), MEDIUM, colors.black),
        ('LINEAFTER', (4, 2), (4, -1), THIN,   colors.black),
        ('LINEAFTER', (5, 2), (5, -1), THIN,   colors.black),
    ]))

    doc.build([tablo])


def aylik_pdf_olustur(ay, yil, cikti_klasoru=".", logo_yolu=None):
    try:
        from pypdf import PdfWriter, PdfReader
        pypdf_var = True
    except ImportError:
        pypdf_var = False

    gun_sayisi = calendar.monthrange(yil, ay)[1]
    print(f"\n{'='*52}")
    print(f"  {ay:02d}/{yil} - Toplam {gun_sayisi} gün")
    if logo_yolu:
        print(f"  Logo: {os.path.basename(logo_yolu)}")
    print(f"{'='*52}\n")

    gecici = os.path.join(cikti_klasoru, "_gecici_gunler")
    os.makedirs(gecici, exist_ok=True)

    pdf_dosyalari = []
    for gun in range(1, gun_sayisi + 1):
        p = os.path.join(gecici, f"gun_{gun:02d}.pdf")
        gun_pdf_olustur(gun, ay, yil, p, logo_yolu)
        pdf_dosyalari.append(p)
        print(f"  ✓ {gun:02d}.{ay:02d}.{yil}")

    birlesik = os.path.join(cikti_klasoru, f"Puantaj_{ay:02d}_{yil}.pdf")
    if pypdf_var:
        try:
            writer = PdfWriter()
            for dosya in pdf_dosyalari:
                for sayfa in PdfReader(dosya).pages:
                    writer.add_page(sayfa)
            with open(birlesik, "wb") as f:
                writer.write(f)
            print(f"\n✅ Birleştirildi → {os.path.basename(birlesik)}")
        except Exception as e:
            print(f"\n⚠️  Birleştirme hatası: {e}")
            birlesik = None
    else:
        print("\n⚠️  pypdf bulunamadı → pip install pypdf")
        birlesik = None

    for dosya in pdf_dosyalari:
        try: os.remove(dosya)
        except: pass
    try: os.rmdir(gecici)
    except: pass

    return birlesik


def yaziciya_gonder(pdf_yolu):
    import subprocess, platform
    print(f"\n🖨️  Yazıcıya gönderiliyor...")
    try:
        if platform.system() == "Windows":
            os.startfile(pdf_yolu, "print")
        else:
            subprocess.run(["lpr", pdf_yolu], check=True)
        print("✅ Gönderildi!")
    except Exception as e:
        print(f"⚠️  Hata: {e}\n  Manuel yazdırın: {pdf_yolu}")


def main():
    print("\n" + "="*52)
    print("  GÜNLÜK PUANTAJ CETVELİ - OTOMATİK YAZICI")
    print("="*52)

    bugun = date.today()
    ay, yil = bugun.month, bugun.year

    girdi = input(f"\n  Ay (1-12) [Enter = {ay}]: ").strip()
    if girdi:
        try:
            ay = int(girdi); assert 1 <= ay <= 12
        except:
            print("  Geçersiz, bu ay kullanılıyor.")
            ay = bugun.month

    girdi = input(f"  Yıl      [Enter = {yil}]: ").strip()
    if girdi:
        try: yil = int(girdi)
        except:
            print("  Geçersiz, bu yıl kullanılıyor.")
            yil = bugun.year

    logo = LOGO_YOLU
    if not logo:
        print("\n  ℹ️  Logo bulunamadı. Scriptle aynı klasöre 'logo.jpg' koyun.")

    birlesik = aylik_pdf_olustur(ay, yil, SCRIPT_DIR, logo)

    if birlesik and os.path.exists(birlesik):
        print(f"\n📄 PDF: {birlesik}")
        c = input("\n🖨️  Yazıcıya göndermek istiyor musunuz? (e/h) [Enter=e]: ").strip().lower()
        if c != "h":
            yaziciya_gonder(birlesik)
        else:
            print(f"  📁 {birlesik}")
    else:
        print("\n⚠️  PDF oluşturulamadı.")

    print("\n" + "="*52)
    input("  Çıkmak için Enter...")


if __name__ == "__main__":
    main()

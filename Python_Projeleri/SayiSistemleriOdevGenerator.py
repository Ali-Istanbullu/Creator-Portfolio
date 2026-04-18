from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_homework():
    # Belgeyi oluştur
    doc = Document()

    # --- KAPAK SAYFASI ---
    title = doc.add_heading('BİLGİSAYAR BİLİMLERİNE GİRİŞ\nSAYI SİSTEMLERİ ÖDEVİ', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("\n\nAdı Soyadı: [Ali İstanbullu]\n")
    run.font.size = Pt(14)
    run.bold = True
    run = p.add_run("Öğrenci No: [25054019]\n")
    run.font.size = Pt(14)
    run = p.add_run("Bölüm: Yazılım Mühendisliği (M.T.O.K)\n")
    run.font.size = Pt(14)
    run = p.add_run("Ders Yürütücüsü: Doç. Dr. Muhammet BAYKARA\n")
    run.font.size = Pt(14)
    
    doc.add_page_break()

    # --- SORU 1 ---
    doc.add_heading('1. Sayı Sistemleri ve Kodlama Kavramları', level=1)
    
    definitions = [
        ("Decimal (Onluk)", "Günlük hayatta kullanılan, tabanı 10 olan, 0-9 arası rakamları içeren sistemdir."),
        ("Binary (İkilik)", "Bilgisayarların ana dili olan, tabanı 2 olan, sadece 0 ve 1 rakamlarını kullanan sistemdir."),
        ("Octal (Sekizlik)", "Tabanı 8 olan, 0-7 arası rakamları kullanan, binary sayıların daha kısa gösterimi için kullanılan sistemdir."),
        ("Hexadecimal (Onaltılık)", "Tabanı 16 olan, 0-9 rakamları ve A-F harflerini kullanan, bellek adresleme ve renk kodlarında yaygın kullanılan sistemdir."),
        ("BCD (Binary Coded Decimal)", "Her bir onluk basamağın ayrı ayrı 4 bitlik binary karşılığı ile yazıldığı kodlama yöntemidir.")
    ]
    
    for title, desc in definitions:
        p = doc.add_paragraph()
        run = p.add_run(title + ": ")
        run.bold = True
        p.add_run(desc)

    # --- SORU 2 ---
    doc.add_heading('2. Decimal Sayı Analizi ve Dönüşümler', level=1)
    doc.add_paragraph("Seçilen 5 rastgele sayının analizi ve dönüşümleri:")

    # Tablo Oluşturma
    table = doc.add_table(rows=1, cols=4)
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Decimal (10)'
    hdr_cells[1].text = 'Binary (2)'
    hdr_cells[2].text = 'Octal (8)'
    hdr_cells[3].text = 'Hexadecimal (16)'

    data = [
        ('25', '11001', '31', '19'),
        ('94', '1011110', '136', '5E'),
        ('150', '10010110', '226', '96'),
        ('255', '11111111', '377', 'FF'),
        ('2024', '11111101000', '3750', '7E8')
    ]

    for d, b, o, h in data:
        row_cells = table.add_row().cells
        row_cells[0].text = d
        row_cells[1].text = b
        row_cells[2].text = o
        row_cells[3].text = h

    doc.add_paragraph("\nÖrnek Analiz (2024): 2x10^3 + 0x10^2 + 2x10^1 + 4x10^0")

    # --- SORU 3 ---
    doc.add_heading('3. Binary Sayıların Decimal Karşılıkları', level=1)
    q3_data = [
        ("1010110", "86"),
        ("1110001", "113"),
        ("10000011", "131")
    ]
    for binary, decimal in q3_data:
        doc.add_paragraph(f"({binary})₂ = ({decimal})₁₀", style='List Bullet')

    # --- SORU 4 ---
    doc.add_heading('4. BCD Sayısının Karşılığı', level=1)
    doc.add_paragraph("(0111 0110) BCD sayısının analizi:")
    doc.add_paragraph("0111 -> 7\n0110 -> 6\nSonuç: 76", style='List Bullet')

    # --- SORU 5 ---
    doc.add_heading('5. Decimal Sayıların Binary Karşılıkları', level=1)
    q5_data = [
        ("39", "100111"),
        ("57", "111001"),
        ("128", "10000000"),
        ("255", "11111111")
    ]
    for dec, bin_val in q5_data:
        doc.add_paragraph(f"{dec} -> {bin_val}", style='List Bullet')

    # --- SORU 6 ---
    doc.add_heading('6. T2 Değerini Bulma', level=1)
    doc.add_paragraph("Soru: (1567)₈ sayısı 16'lık tabana çevrildiğinde T₂ (en sol basamak) ne olur?")
    doc.add_paragraph("Çözüm Adımları:")
    doc.add_paragraph("1. Octal -> Binary: 001 101 110 111 (1 5 6 7)", style='List Number')
    doc.add_paragraph("2. Binary -> Hex (4'erli grup): 0011 0111 0111", style='List Number')
    doc.add_paragraph("3. Hex Karşılığı: 3 7 7", style='List Number')
    doc.add_paragraph("Sonuç (T₂): 3")

    # --- SORU 7 ---
    doc.add_heading('7. Virgüllü Binary Sayıların Dönüşümü', level=1)
    
    doc.add_heading('a) 1101.011', level=2)
    doc.add_paragraph("Tam Kısım (1101) = 13")
    doc.add_paragraph("Kesir Kısım (.011) = 0.25 + 0.125 = 0.375")
    doc.add_paragraph("Sonuç: 13.375")

    doc.add_heading('b) 101.1001', level=2)
    doc.add_paragraph("Tam Kısım (101) = 5")
    doc.add_paragraph("Kesir Kısım (.1001) = 0.5 + 0.0625 = 0.5625")
    doc.add_paragraph("Sonuç: 5.5625")

    # --- SORU 8 ---
    doc.add_heading('8. Çoktan Seçmeli Sorular (Vize Formatı)', level=1)
    
    questions = [
        ("1. İkilik tabandaki (1101) sayısından (1010) sayısını 1'e tümleyen yöntemiyle çıkardığımızda sonuç nedir?", 
         "A) 0001", "B) 0010", "C) 1001", "D) 0011", "E) 1000", "D"),
        
        ("2. (FA54) hexadecimal sayısının onluk karşılığı hesaplanırken kullanılan en büyük basamak ağırlığı nedir?", 
         "A) 16^0", "B) 16^1", "C) 16^2", "D) 16^3", "E) 16^4", "D"),
        
        ("3. (101.1001) binary sayısının onluk karşılığı nedir?", 
         "A) 5.25", "B) 5.5625", "C) 5.9", "D) 6.125", "E) 4.75", "B"),
        
        ("4. Bilgisayarda negatif sayıların temsili için en yaygın kullanılan yöntem hangisidir?", 
         "A) BCD", "B) 2'ye Tümleyen", "C) 1'e Tümleyen", "D) ASCII", "E) Gray Kod", "C"),
         
        ("5. (0111 0110) BCD sayısı onluk sistemde kaçtır?", 
         "A) 118", "B) 76", "C) 86", "D) 54", "E) Hata", "B"),
         
        ("6. (1567) octal sayısı hex tabanına dönüştürüldüğünde en soldaki basamak ne olur?", 
         "A) 1", "B) 3", "C) 5", "D) 7", "E) F", "B"),

        ("7. Dijital sistemlerin analog sistemlere göre avantajı hangisi DEĞİLDİR?", 
         "A) Gürültü bağışıklığı", "B) Kolay veri saklama", "C) Sonsuz hassasiyet", "D) Programlanabilirlik", "E) Ucuz devreler", "C"),

        ("8. 8 bitlik işaretli (signed) en küçük tamsayı kaçtır?", 
         "A) -127", "B) -128", "C) -255", "D) 0", "E) -256", "B"),

        ("9. (2024) sayısını ifade etmek için en az kaç bit gerekir?", 
         "A) 8", "B) 10", "C) 11", "D) 12", "E) 16", "C"),

        ("10. ASCII tablosunda 'A'=65 ise 'C' karakterinin binary karşılığı nedir?", 
         "A) 0100 0001", "B) 0100 0010", "C) 0100 0011", "D) 0100 0100", "E) 0100 0101", "C")
    ]

    for q_text, a, b, c, d, e, ans in questions:
        p = doc.add_paragraph()
        p.add_run(q_text).bold = True
        doc.add_paragraph(f"{a}\n{b}\n{c}\n{d}\n{e}")
        doc.add_paragraph(f"Doğru Cevap: {ans}", style='Intense Quote')
        doc.add_paragraph("-" * 20)

    # --- SORU 9 ---
    doc.add_page_break()
    doc.add_heading('9. Araştırma Raporu: Sayı Sistemlerinin Kullanım Alanları', level=1)
    
    report_text = """
    1. GİRİŞ
    İnsanoğlu tarih boyunca nicelikleri ifade etmek için çeşitli semboller ve sistemler geliştirmiştir. Günlük hayatta parmak hesabına dayanan Onluk (Decimal) sayı sistemi evrensel kabul görse de, dijital devrimle birlikte Binary (İkilik), Hexadecimal (Onaltılık) ve Octal (Sekizlik) sistemler modern mühendisliğin alfabesi haline gelmiştir. Bu rapor, sayı sistemlerinin sadece matematiksel birer ifade olmaktan öte; yapay zekadan kriptografiye, renk teknolojilerinden nesnelerin internetine (IoT) kadar geniş bir spektrumda nasıl hayati bir rol oynadığını incelemektedir.

    2. BİLGİSAYAR MİMARİSİ VE MAKİNE DİLİ
    Bilgisayarların "beyni" olarak nitelendirilen işlemciler (CPU), temelde milyarlarca mikroskobik transistörden oluşur. Bu transistörlerin yalnızca iki fiziksel durumu vardır: Akım var (1) veya akım yok (0).
    - Makine Dili: Yazılan en karmaşık Python veya Java kodu bile en nihayetinde işlemcinin anlayabileceği "0" ve "1" dizilerine (Binary) dönüştürülür.
    - Assembly Dili: Binary kodların insanlar tarafından okunması zor olduğu için, bu kodlara karşılık gelen Hexadecimal kısaltmalar kullanılır. Örneğin, bellekteki bir adresi 110100111010 yerine D3A olarak ifade etmek, hata oranını düşürür.

    3. VERİ SIKIŞTIRMA TEKNOLOJİLERİ (SES VE VİDEO)
    Dijital medya, sayı sistemlerinin en yoğun kullanıldığı alanlardan biridir. Analog ses dalgaları veya görüntüler, dijital ortama aktarılırken "örnekleme" (sampling) işlemine tabi tutulur.
    - Video Sıkıştırma (MPEG/H.264): Algoritmalar, kareler arasındaki değişmeyen pikselleri tek tek saklamak yerine, hexadecimal renk kodları ve matematiksel vektörlerle ifade ederek dosya boyutunu küçültür.
    - Ses Kodlama (MP3/AAC): Ses dalgaları binary sayısal değerlere dönüştürülür.

    4. RENK TEORİSİ VE WEB TASARIMI (HEX KODLARI)
    Dijital ekranlar, renkleri oluşturmak için Kırmızı (Red), Yeşil (Green) ve Mavi (Blue) ışık kaynaklarını kullanır (RGB). Her bir renk kanalı 0 ile 255 arasında bir değer alır. Web tasarımında bu değerler 16'lık sisteme çevrilerek #FFFFFF (Beyaz) veya #FF0000 (Kırmızı) şeklinde kullanılır.

    5. KRİPTOGRAFİ VE VERİ GÜVENLİĞİ
    Bankacılık işlemlerinden mesajlaşmaya kadar her veri şifrelenmektedir. Modern şifreleme (RSA gibi), devasa büyüklükteki sayıların (binary olarak yüzlerce basamaklı) asal çarpanlarına ayrılmasının zorluğuna dayanır. Anahtarlar genellikle Hexadecimal formatta (Örn: 256-bit anahtar) oluşturulur.

    6. YAPAY ZEKA VE MAKİNE ÖĞRENİMİ (GPU HESAPLAMALARI)
    Yapay zeka modelleri kelimeleri "Vektör" adı verilen sayı dizilerine dönüştürür. Trilyonlarca çarpma işlemi yapılırken hassasiyeti korumak için Floating Point 16 (FP16) gibi özel binary formatlar kullanılır.

    7. SONUÇ
    Sayı sistemleri, modern dünyanın görünmez iskeletidir. Sadece matematiksel bir soyutlama değil, mühendisliğin en temel çözüm aracıdır. Decimal sistem insan algısı için ne kadar vazgeçilmezse, Binary ve Hexadecimal sistemler de teknolojinin sürdürülebilirliği, hızı ve güvenliği için o derece kritiktir.
    """
    
    doc.add_paragraph(report_text)

    # Dosyayı Kaydet
    doc.save('Sayi_Sistemleri_Odevi.docx')
    print("Ödev dosyanız 'Sayi_Sistemleri_Odevi.docx' olarak başarıyla oluşturuldu!")

if __name__ == "__main__":
    create_homework()
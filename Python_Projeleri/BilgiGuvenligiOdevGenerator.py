from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

def create_word_docx():
    # 1. Belge Oluşturma
    doc = Document()

    # --- GENEL AYARLAR (Yazı Tipi: Times New Roman, Boyut: 12) ---
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)

    # Başlık Ekleme Fonksiyonu
    def add_heading(text, level=1):
        heading = doc.add_heading(text, level=level)
        run = heading.runs[0]
        run.font.name = 'Times New Roman'
        run.font.color.rgb = RGBColor(0, 0, 0) # Siyah renk
        if level == 0:
            run.font.size = Pt(16)
            run.font.bold = True
            heading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        else:
            run.font.size = Pt(12)
            run.font.bold = True

    # --- BAŞLIK VE ÖĞRENCİ BİLGİLERİ ---
    add_heading("BİLGİSAYAR BİLİMLERİNE GİRİŞ - ÖDEV 14", level=0)
    
    p_info = doc.add_paragraph()
    p_info.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run_info = p_info.add_run("\nAd Soyad: [ADINIZI BURAYA YAZIN]\nÖğrenci No: [NUMARANIZI BURAYA YAZIN]\n")
    run_info.font.bold = True

    doc.add_paragraph("-" * 70).alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    # --- SORU 1 ---
    add_heading("1. Bilgi Güvenliği Nedir?", level=1)
    doc.add_paragraph("Bilgi güvenliği; bilginin izinsiz erişimden, kullanımdan, ifşa edilmesinden, yok edilmesinden, değiştirilmesinden veya hasar görmesinden korunması işlemidir. Bu koruma, bilginin hem dijital (siber) ortamda hem de fiziksel ortamda (kağıt, sunucu odası vb.) güvence altına alınmasını kapsar.")

    # --- SORU 2 ---
    add_heading("2. Bilgi Güvenliğinin Temel Unsurları (CIA ve Ekler)", level=1)
    p2 = doc.add_paragraph()
    p2.add_run("Gizlilik (Confidentiality): ").bold = True
    p2.add_run("Bilginin sadece yetkisi olan kişilerce erişilebilir olmasıdır. Yetkisiz kişilerin veriyi görmesi engellenir (Örn: Şifreleme).\n")
    p2.add_run("Bütünlük (Integrity): ").bold = True
    p2.add_run("Bilginin doğruluğunun korunmasıdır. Verinin yetkisiz kişilerce değiştirilmemesi veya bozulmaması anlamına gelir.\n")
    p2.add_run("Erişilebilirlik (Availability): ").bold = True
    p2.add_run("Sistemlerin ihtiyaç duyulduğu her an yetkili kullanıcılar için çalışır durumda olmasıdır (Süreklilik).\n")
    p2.add_run("İnkar Edememe: ").bold = True
    p2.add_run("Bir kişinin yaptığı işlemi (log kayıtları ve dijital imza ile) sonradan reddedememesidir.\n")
    p2.add_run("Kimlik Tespiti: ").bold = True
    p2.add_run("Sisteme giren kişinin iddia ettiği kişi olduğunun (parola/ID ile) doğrulanmasıdır.")

    # --- SORU 3 ---
    add_heading("3. 'Teknoloji Güvenliği Tam Çözmez' Değerlendirmesi", level=1)
    doc.add_paragraph("Güvenlik sadece teknolojik bir ürün (Firewall, Antivirüs vb.) değil, yaşayan bir süreçtir. Teknoloji ne kadar güçlü olursa olsun, sistemin en zayıf halkası genellikle insan faktörüdür.\n\n• İç Tehditler: Yetkili bir çalışanın kötü niyeti teknolojiyle tam engellenemez.\n• Sosyal Mühendislik: İnsanların kandırılması en güçlü şifrelemeyi bile aşabilir.\n• Fiziksel Riskler: Deprem veya yangın sunucuları fiziksel olarak yok edebilir.")

    # --- SORU 4 ---
    add_heading("4. 5651 Yasasına Göre Loglama", level=1)
    doc.add_paragraph("5651 sayılı kanun gereği loglama şu şekilde yapılır:\n1. IP Dağıtım Logları: İç ağdaki kullanıcıların IP hareketleri kaydedilir.\n2. Zaman Damgası (Time Stamp): Log dosyalarının değiştirilmediğini ve belirli bir tarihte oluştuğunu kanıtlamak için yetkili zaman sunucusu ile damgalanır.\n3. Hashleme: Dosyanın bütünlüğünün bozulmadığını garanti altına almak için kriptografik özet (Hash) alınır.\n4. Saklama: Bu kayıtlar yasal süre boyunca saklanır.")

    # --- SORU 5 ---
    add_heading("5. Sosyal Mühendislik Senaryoları ve Politika", level=1)
    p5 = doc.add_paragraph()
    p5.add_run("Senaryolar:\n").bold = True
    p5.add_run("• Phishing (Genel): 'Netflix üyeliğiniz iptal edildi' maili ile kredi kartı çalmak.\n")
    p5.add_run("• Smishing (SMS): 'Kargonuz teslim edilemedi' SMS'i ile telefona virüs indirmek.\n")
    p5.add_run("• Vishing (Sesli): Telefonda kendini polis/savcı olarak tanıtıp para istemek.\n")
    p5.add_run("• Spear Phishing (Hedefli): Fırat Üni. öğrencisine özel 'OBS not girişi hatası' maili atmak.\n\n")
    
    p5.add_run("Kurum Politikası (10 Madde):\n").bold = True
    policy_items = [
        "Kaynağı belirsiz linklere tıklanmamalıdır.",
        "Telefonda parola/kimlik bilgisi paylaşılmamalıdır.",
        "Bilgisayar başından kalkarken ekran kilitlenmelidir (Win+L).",
        "Şirket onayı olmayan USB bellekler bilgisayarlara takılmamalıdır.",
        "Şifreler en az 8 haneli, karmaşık olmalı ve düzenli değiştirilmelidir.",
        "Şifreler kağıda yazılıp monitöre yapıştırılmamalıdır.",
        "Ortak Wi-Fi ağlarından şirket sistemlerine girilmemelidir.",
        "Acil para transferi talepleri telefonla teyit edilmelidir.",
        "Antivirüs güncellemeleri kapatılmamalıdır.",
        "Ofiste şüpheli kişiler güvenliğe bildirilmelidir."
    ]
    for i, item in enumerate(policy_items, 1):
        p5.add_run(f"{i}. {item}\n")

    # --- SORU 6 ---
    add_heading("6. Gerçek Hayattan Siber Olay", level=1)
    doc.add_paragraph("Olay: Yemeksepeti Veri İhlali (2021)\nÖzet: Hackerlar veritabanına sızarak milyonlarca kullanıcının ad, soyad, adres ve telefon bilgilerini çaldı.\nİhlal Edilen CIA Bileşeni: Gizlilik (Confidentiality) - (Veriler yetkisiz kişilerin eline geçtiği için).\nSonuçlar: Kurumsal itibar kaybı, KVKK cezası ve kullanıcı güveninin sarsılması.")

    # --- SORU 7 ---
    add_heading("7. Sosyal Mühendislik E-posta Tasarımları", level=1)
    p7 = doc.add_paragraph()
    p7.add_run("1. Phishing (Genel):\n").bold = True
    p7.add_run("Konu: Netflix Ödemeniz Alınamadı\nİçerik: 'Üyeliğinizin iptal olmaması için 24 saat içinde ödeme bilgilerinizi güncelleyin.'\nTeknik: Hizmet kesintisi korkusu ve aciliyet.\n\n")
    
    p7.add_run("2. Spear Phishing (Hedefli):\n").bold = True
    p7.add_run("Konu: DİKKAT: OBS Not Girişi Hatası - [Öğrenci No]\nİçerik: 'Sayın öğrencimiz, transkriptinizde hata tespit edildi. Silinmemesi için giriş yapıp teyit edin.'\nTeknik: Kurumsal Güven (Trust) ve Kişiselleştirme.\n\n")
    
    p7.add_run("3. CEO Fraud (CEO Dolandırıcılığı):\n").bold = True
    p7.add_run("Konu: ÇOK ACİL: Yasal İnceleme ve Veri Kontrolü\nİçerik: 'Merhaba Aleyna, ben yeni CEO'nuz Emin Burakoğlu. Yaptığınız hatadan dolayı verilerinizi kontrol etmemiz lazım. Kullanıcı adı ve şifrenizi hemen yanıtlayın, yoksa işten çıkarılabilir ve mahkemelik olabilirsiniz.'\nTeknik: Otorite, Korku ve Baskı.")

    # --- SORU 8 ---
    add_heading("8. Kariyer Haritası (Penetration Tester)", level=1)
    doc.add_paragraph("Alan: Sızma Testi Uzmanı (Beyaz Şapkalı Hacker)\n\nGerekli Teknik Bilgiler:\n• Ağ Temelleri (TCP/IP, OSI)\n• Linux (Kali Linux)\n• Scripting (Python, Bash)\n• Web Güvenliği (OWASP Top 10)\n\nKullanılan Araçlar: Nmap, Metasploit, Wireshark, Burp Suite.\nSertifikalar: CEH (Teorik), OSCP (Pratik).\n\n1 Yıllık Plan:\n• 1-3 Ay: Network+ ve Linux temelleri.\n• 4-6 Ay: Python araçları geliştirme, Nmap.\n• 7-9 Ay: Web açıkları ve TryHackMe.\n• 10-12 Ay: HackTheBox ve OSCP hazırlığı.")

    # --- SORU 9 ---
    add_heading("9. Risk Analizi Tablosu ve Hesabı", level=1)
    doc.add_paragraph("A) Risk Analizi Tablosu")

    # Tablo Oluşturma
    table = doc.add_table(rows=1, cols=5)
    table.style = 'Table Grid' # Çizgili tablo stili
    
    # Başlık Satırı
    hdr_cells = table.rows[0].cells
    headers = ["Varlık (Asset)", "Tehdit (Threat)", "Zaafiyet (Vulnerability)", "Kontrol (Control)", "Risk Seviyesi"]
    for i, header in enumerate(headers):
        hdr_cells[i].text = header
        hdr_cells[i].paragraphs[0].runs[0].font.bold = True

    # Veri Satırları
    data = [
        ["Web Sunucusu", "DDoS Saldırısı", "Yetersiz bant genişliği", "CDN ve Anti-DDoS", "Yüksek"],
        ["Müşteri Veritabanı", "SQL Injection", "Filtrelenmemiş Girdi", "WAF (Güvenlik Duvarı)", "Kritik"],
        ["Personel Bilgisayarı", "Fidye Yazılımı", "Farkındalık Eksikliği", "Yedekleme ve Eğitim", "Orta"]
    ]

    for row_data in data:
        row_cells = table.add_row().cells
        for i, cell_text in enumerate(row_data):
            row_cells[i].text = cell_text

    # Hesaplama Kısmı
    doc.add_paragraph("\nB) Nicel Risk Analizi Hesabı (Quantitative Analysis)")
    p9b = doc.add_paragraph()
    p9b.add_run("Senaryo: ").bold = True
    p9b.add_run("E-Ticaret sitesinin DDoS saldırısı sonucu hizmet verememesi.\n")
    p9b.add_run("1. SLE (Tek Seferlik Kayıp): ").bold = True
    p9b.add_run("200.000 $\n")
    p9b.add_run("2. ARO (Yıllık Gerçekleşme Oranı): ").bold = True
    p9b.add_run("5 (Yılda 5 kez)\n")
    p9b.add_run("3. ALE (Yıllık Beklenen Kayıp): ").bold = True
    p9b.add_run("200.000 $ x 5 = 1.000.000 $")

    doc.add_paragraph("C) Açıklama:\nTabloya göre organizasyonun en kritik varlığı veritabanıdır. Ancak en büyük finansal kayıp riski (Yıllık 1 Milyon Dolar) DDoS saldırısındadır. Bu nedenle öncelikli olarak Anti-DDoS yatırımı yapılmalıdır.")

    # Dosyayı Kaydetme
    doc.save("Odev14_Cevaplari.docx")
    print("Word dosyası başarıyla oluşturuldu: Odev14_Cevaplari.docx")

# Fonksiyonu çalıştır
if __name__ == "__main__":
    create_word_docx()
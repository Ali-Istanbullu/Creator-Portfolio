from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_spotify_lab_word():
    # Yeni bir Word belgesi oluştur
    doc = Document()

    # Başlık
    title = doc.add_heading('Laboratuvar — Hafta 2', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_heading("Nesne ve Sınıf Kavramları: Spotify'ı Analiz Et", level=1)

    # Giriş Bilgileri
    doc.add_paragraph(
        "🎯 Bu laboratuvarın amacı:\n"
        "Gerçek bir yazılım sistemini — Spotify'ı — nesne yönelimli gözle analiz etmek.\n"
        "Henüz kod yazmıyoruz. Sadece düşünüyoruz, modelliyoruz, sorguluyoruz."
    )
    doc.add_paragraph("⏱ Toplam süre: 90 dakika")
    doc.add_paragraph("📥 Teslim: Tüm cevaplarını Debsis sisteminde tanımlanacak ödev üzerinden gönder →\n🔗 [Dersin debsis ortamını takip ediniz]")
    
    doc.add_paragraph() # Boşluk
    doc.add_heading("🎵 Senaryoyu Tanı", level=2)
    doc.add_paragraph(
        "Spotify, dünya genelinde 600 milyondan fazla kullanıcıya sahip bir müzik "
        "akış platformudur. Kullanıcılar şarkı dinler, çalma listesi oluşturur, "
        "sanatçıları takip eder ve podcast yayınlarına abone olur.\n\n"
        "Spotify'ın yazılım mühendisleri bu sistemi tasarlarken "
        "yüzlerce farklı sınıf yazmak zorunda kaldı.\n"
        "Bugün sen de o mühendislerden biri gibi düşüneceksin."
    )

    # Görev 1
    doc.add_heading("📋 Görev 1 — Tanıma (15 dakika)", level=2)
    doc.add_paragraph("Aşağıdaki listede Spotify sistemine ait kavramlar var.\nHer birinin karşısına Sınıf mı yoksa Nesne mi olduğunu yaz.")

    # Görev 1 Tablosu
    table1_data = [
        ("1", "Şarkı"),
        ("2", "Ahmet'in çalma listesi \"Lo-fi Çalışma Müzikleri\""),
        ("3", "Kullanıcı"),
        ("4", "The Weeknd'in \"Blinding Lights\" adlı şarkısı"),
        ("5", "Çalma Listesi"),
        ("6", "@ferhatucar kullanıcı adlı Premium hesap"),
        ("7", "Podcast"),
        ("8", "\"Siyah Delik\" adlı Türkçe bilim podcast'inin 3. bölümü"),
        ("9", "Sanatçı"),
        ("10", "Abonelik")
    ]
    
    table1 = doc.add_table(rows=1, cols=4)
    table1.style = 'Table Grid'
    hdr_cells = table1.rows[0].cells
    hdr_cells[0].text = '#'
    hdr_cells[1].text = 'Kavram'
    hdr_cells[2].text = 'Sınıf mı / Nesne mi?'
    hdr_cells[3].text = 'Gerekçe'

    for idx, kavram in table1_data:
        row_cells = table1.add_row().cells
        row_cells[0].text = idx
        row_cells[1].text = kavram

    doc.add_paragraph("💡 İpucu: Somut, belirli, tek bir örnek mi? → Nesne.\nSoyut, şablon, birçok örnek üretebileceğin kalıp mı? → Sınıf.")
    doc.add_paragraph()

    # Görev 2
    doc.add_heading("🔍 Görev 2 — Derinleşme (30 dakika)", level=2)
    doc.add_paragraph("Aşağıdaki iki sınıfı tam olarak analiz et.\nHer sınıf için tabloyu eksiksiz doldur.")

    # Sınıf 1: Şarkı
    doc.add_heading("🎵 Sınıf: Şarkı (Song)", level=3)
    doc.add_paragraph("Durum (State) — Bu sınıfa ait nesnelerin sahip olabileceği özellikler:")
    
    table2_1 = doc.add_table(rows=6, cols=3)
    table2_1.style = 'Table Grid'
    hdr = table2_1.rows[0].cells
    hdr[0].text = '#'
    hdr[1].text = 'Özellik Adı'
    hdr[2].text = 'Örnek Değer'
    for i in range(1, 6): table2_1.rows[i].cells[0].text = str(i)

    doc.add_paragraph("\nDavranış (Behavior) — Bu sınıfa ait nesnelerin yapabileceği eylemler:")
    table2_2 = doc.add_table(rows=4, cols=3)
    table2_2.style = 'Table Grid'
    hdr = table2_2.rows[0].cells
    hdr[0].text = '#'
    hdr[1].text = 'Eylem Adı'
    hdr[2].text = 'Ne İş Yapar?'
    for i in range(1, 4): table2_2.rows[i].cells[0].text = str(i)

    doc.add_paragraph("\nBu sınıftan 3 farklı nesne üret:")
    table2_3 = doc.add_table(rows=4, cols=4)
    table2_3.style = 'Table Grid'
    hdr = table2_3.rows[0].cells
    hdr[0].text = 'Nesne'
    hdr[1].text = 'Özellik 1 (başlık)'
    hdr[2].text = 'Özellik 2 (sanatçı)'
    hdr[3].text = 'Özellik 3 (süre)'
    for i in range(1, 4): table2_3.rows[i].cells[0].text = f"Nesne {i}"

    # Sınıf 2: Kullanıcı (Görselde adı kesilmiş ama tablodan anlaşılıyor)
    doc.add_heading("\n👤 Sınıf: Kullanıcı (User)", level=3)
    doc.add_paragraph("Durum (State):")
    table_u1 = doc.add_table(rows=6, cols=3)
    table_u1.style = 'Table Grid'
    hdr = table_u1.rows[0].cells
    hdr[0].text = '#'
    hdr[1].text = 'Özellik Adı'
    hdr[2].text = 'Örnek Değer'
    for i in range(1, 6): table_u1.rows[i].cells[0].text = str(i)

    doc.add_paragraph("\nDavranış (Behavior):")
    table2_4 = doc.add_table(rows=4, cols=3)
    table2_4.style = 'Table Grid'
    hdr = table2_4.rows[0].cells
    hdr[0].text = '#'
    hdr[1].text = 'Eylem Adı'
    hdr[2].text = 'Ne İş Yapar?'
    for i in range(1, 4): table2_4.rows[i].cells[0].text = str(i)

    doc.add_paragraph("\nBu sınıftan 3 farklı nesne üret:")
    table2_5 = doc.add_table(rows=4, cols=4)
    table2_5.style = 'Table Grid'
    hdr = table2_5.rows[0].cells
    hdr[0].text = 'Nesne'
    hdr[1].text = 'Kullanıcı adı'
    hdr[2].text = 'Abonelik türü'
    hdr[3].text = 'Kayıt tarihi'
    for i in range(1, 4): table2_5.rows[i].cells[0].text = f"Nesne {i}"
    
    doc.add_paragraph()

    # Görev 3
    doc.add_heading("🛠️ Görev 3 — Kendi Sınıfını Tasarla (25 dakika)", level=2)
    doc.add_paragraph(
        "Spotify sisteminde aşağıdaki sınıflardan birini seç ve\n"
        "sıfırdan eksiksiz tasarla. Görev 2'deki format aynı.\n\n"
        "Seçenekler:\n"
        "• Sanatçı (Artist)\n"
        "• Podcast\n"
        "• Abonelik (Subscription)\n"
        "• Çalma Listesi (Playlist)\n"
        "• Bildirim (Notification)"
    )
    doc.add_paragraph("Seçtiğim sınıf: __________________________\n")

    doc.add_paragraph("Durum (en az 5 özellik):")
    table3_1 = doc.add_table(rows=6, cols=3)
    table3_1.style = 'Table Grid'
    hdr = table3_1.rows[0].cells
    hdr[0].text = '#'
    hdr[1].text = 'Özellik Adı'
    hdr[2].text = 'Örnek Değer'
    for i in range(1, 6): table3_1.rows[i].cells[0].text = str(i)

    doc.add_paragraph("\nDavranış (en az 3 eylem):")
    table3_2 = doc.add_table(rows=4, cols=3)
    table3_2.style = 'Table Grid'
    hdr = table3_2.rows[0].cells
    hdr[0].text = '#'
    hdr[1].text = 'Eylem Adı'
    hdr[2].text = 'Ne İş Yapar?'
    for i in range(1, 4): table3_2.rows[i].cells[0].text = str(i)

    doc.add_paragraph("\n3 farklı nesne örneği:")
    table3_3 = doc.add_table(rows=4, cols=4)
    table3_3.style = 'Table Grid'
    hdr = table3_3.rows[0].cells
    hdr[0].text = 'Nesne'
    hdr[1].text = 'Özellik 1'
    hdr[2].text = 'Özellik 2'
    hdr[3].text = 'Özellik 3'
    for i in range(1, 4): table3_3.rows[i].cells[0].text = f"Nesne {i}"
    
    doc.add_paragraph()

    # Sorular
    doc.add_heading("Sorular", level=2)
    doc.add_paragraph("Soru 3:\nSpotify'da 600 milyon kullanıcı var.\nMühendisler \"Kullanıcı\" sınıfını kaç kez yazmıştır?\nBu ne anlama geliyor?")
    doc.add_paragraph("Cevabınız: ____________________________________________________________________\n")

    doc.add_paragraph("Soru 4 — Bonus (Zorunlu Değil):\nSpotify sistemine sen eklemek istediğin yeni bir özellik olsaydı, bunun için hangi yeni sınıfı tasarlardın?\nKısaca açıkla.")
    doc.add_paragraph("Cevabınız: ____________________________________________________________________\n")
    
    # Teslim
    doc.add_heading("📤 Teslim", level=2)
    doc.add_paragraph(
        "Tüm cevaplarını Debsis üzerinden gönder:\n"
        "🔗 [Ödev tanımı debsis üzerinde yapılacaktır, yukarıdaki formatta cevapları içeren dosyayı PDF olarak yükleme zorunluluğu vardır.]\n\n"
        "⏰ Son teslim: İçerikleri mümkün olduğunca Lab saati içerisinde yapılacak. Yetiştiremeyen öğrencilerimiz için gün sonuna dek debsis yükleme sistemi açık kalacaktır."
    )
    doc.add_paragraph(
        "✅ Başarı kriteri:\n"
        "Tablolar eksiksiz doldurulmuş, sorgulama soruları kendi cümlelerinle cevaplanmış ve en az 1 özgün sınıf tasarımı yapılmış olmalı."
    )

    # Dosyayı kaydet
    filename = "Spotify_Nesne_ve_Sinif_Laboratuvar_Hafta_2.docx"
    doc.save(filename)
    print(f"Word belgesi başarıyla oluşturuldu: {filename}")

if __name__ == "__main__":
    create_spotify_lab_word()
import os

def create_full_homework():
    # HTML içeriği (Word bunu tablo ve renkli şema olarak kusursuz okur)
    html_content = """
    <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
    <head>
        <meta charset='utf-8'>
        <title>İşletim Sistemleri Ödevi</title>
        <style>
            body { font-family: 'Calibri', sans-serif; line-height: 1.5; }
            h1 { color: #2E74B5; border-bottom: 2px solid #2E74B5; padding-bottom: 5px; margin-top: 30px; }
            h2 { color: #1F4D78; margin-top: 20px; }
            table { border-collapse: collapse; width: 100%; margin-top: 10px; margin-bottom: 10px; }
            th, td { border: 1px solid black; padding: 10px; text-align: left; vertical-align: top; }
            th { background-color: #D9E1F2; font-weight: bold; }
            .highlight { font-weight: bold; color: #C00000; }
            
            /* Soru 1 Şeması için Tasarım */
            .schema-box { padding: 20px; text-align: center; border: 2px solid #333; margin: 10px; font-weight: bold; }
            .layer-1 { background-color: #E2F0D9; } /* Kullanıcı */
            .layer-2 { background-color: #FFF2CC; } /* Kabuk */
            .layer-3 { background-color: #FCE4D6; } /* Çekirdek */
            .layer-4 { background-color: #FF0000; color: white; padding: 30px; } /* DONANIM (KALP) */
        </style>
    </head>
    <body>

    <h1 style="text-align:center; border:none; font-size: 24pt;">İŞLETİM SİSTEMLERİ ÖDEV RAPORU</h1>

    <h1>1. İşletim Sistemi Nedir? (Kavramsal Yapı ve Analiz)</h1>
    <p><b>Tanım ve Benzetme (Öğrenci Yorumu):</b><br>
    İşletim sistemi, bilgisayarın <span class="highlight">KALBİDİR</span>. Nasıl ki kalp, vücuttaki organlara kan pompalayarak onların çalışmasını sağlıyorsa; işletim sistemi de donanım birimlerine (işlemci, RAM) veri ve komut pompalayarak bilgisayarın yaşamasını sağlar. Kalp durursa vücut ölür; işletim sistemi çökerse donanım, metal yığınından farksızdır.</p>
    
    <h3>Kavramsal Şema (Donanım-Yazılım İlişkisi):</h3>
    <div class="schema-box layer-1">
        EN DIŞ KATMAN: KULLANICI ve UYGULAMALAR (User Mode)
        <div class="schema-box layer-2">
            ARA KATMAN: KABUK (Shell) - Emiri Taşıyan
            <div class="schema-box layer-3">
                İÇ KATMAN: ÇEKİRDEK (Kernel) - Yönetici
                <div class="schema-box layer-4">
                    MERKEZ: DONANIM (KALP)<br>Sistemin Güç Kaynağı
                </div>
            </div>
        </div>
    </div>

    <h1>2. Microsoft Windows Serüveni ve Özellikleri</h1>
    <p>Aşağıdaki zaman çizelgesi, Windows sürümlerinin çıkış yıllarını ve getirdiği temel yenilikleri içerir.</p>
    
    <table>
        <tr>
            <th style="width:15%">Yıl / Sürüm</th>
            <th>Temel Özellikler ve Yenilikler</th>
        </tr>
        <tr>
            <td>1990<br><b>Windows 3.x</b></td>
            <td>Tam bir işletim sistemi değil, DOS üzerinde çalışan bir arayüzdü. Pencereler, simgeler ve fare kullanımı yaygınlaştı. Çoklu görev (Multitasking) sınırlıydı.</td>
        </tr>
        <tr>
            <td>1995<br><b>Windows 95</b></td>
            <td><b>Devrimsel Sürüm:</b> "Başlat" menüsü ve Görev Çubuğu ilk kez geldi. "Tak ve Çalıştır" (Plug&Play) özelliği tanıtıldı. Hala DOS tabanlıydı.</td>
        </tr>
        <tr>
            <td>1998<br><b>Windows 98</b></td>
            <td>İnternet entegrasyonu (Internet Explorer) ve USB desteği gelişti. Multimedya özellikleri arttı ama mavi ekran hataları sıktı.</td>
        </tr>
        <tr>
            <td>2001<br><b>Windows XP</b></td>
            <td><b>NT Mimarisine Geçiş:</b> Ev kullanıcıları için dönüm noktasıdır. DOS tabanı bırakıldı, profesyonel NT çekirdeğine geçildi. Çok kararlı, renkli arayüzlü ve güvenliydi.</td>
        </tr>
        <tr>
            <td>2009<br><b>Windows 7</b></td>
            <td>Vista'nın hantal yapısı düzeltildi. Aero arayüzü, görev çubuğu önizlemeleri ve yüksek performans ile en sevilen sürümlerden biri oldu.</td>
        </tr>
        <tr>
            <td>2012<br><b>Windows 8</b></td>
            <td>Radikal değişiklik. Başlat menüsü kaldırıldı, yerine tabletler için "Metro Arayüzü" (Kutucuklar) getirildi. Kullanıcılar tarafından çok eleştirildi.</td>
        </tr>
    </table>

    <h3>DOS Tabanlı vs. NT Tabanlı Sürümler Arasındaki Fark:</h3>
    <ul>
        <li><b>DOS Tabanlı (Win 95/98):</b> Temeli eskidir. Bir program çökerse genellikle tüm bilgisayar kilitlenir (Mavi Ekran). Güvenlik açıkları fazladır.</li>
        <li><b>NT (New Technology) Tabanlı (XP, 7, 10):</b> Donanımı doğrudan yöneten, hatayı izole edebilen (bir program çökünce sistem çalışmaya devam eder), dosya izinleri olan profesyonel mimaridir.</li>
    </ul>

    <h1>3. İşletim Sistemleri Karşılaştırması</h1>
    <table>
        <tr>
            <th>Özellik</th>
            <th>Windows</th>
            <th>Linux</th>
            <th>macOS</th>
        </tr>
        <tr>
            <td><b>Çekirdek</b></td>
            <td>Hibrit Çekirdek (NT)</td>
            <td>Monolitik Çekirdek (Açık Kaynak)</td>
            <td>Hibrit Çekirdek (XNU/Darwin)</td>
        </tr>
        <tr>
            <td><b>Felsefe</b></td>
            <td>Ticari Ürün</td>
            <td>Topluluk Odaklı (Halkla Çalışır)</td>
            <td>Kapalı Ekosistem (Walled Garden)</td>
        </tr>
        <tr>
            <td><b>Güvenlik</b></td>
            <td>En çok saldırılan sistem.</td>
            <td>İzin yapısı (Root) katı, güvenli.</td>
            <td>Donanım kilitli, virüs riski düşük.</td>
        </tr>
        <tr>
            <td><b>Hedef Kitle</b></td>
            <td>Genel, Oyuncu, Ofis</td>
            <td>Yazılımcı, Sunucu Yöneticisi</td>
            <td>Tasarımcı, İçerik Üretici</td>
        </tr>
    </table>

    <h1>4. Denetim Masası ve Kişiselleştirme</h1>
    <p><b>a) Masaüstü Arka Planı Değiştirme:</b><br>
    Masaüstü Sağ Tık > Kişiselleştir > Arka Plan > Gözat seçeneği ile resim seçildi.<br>
    <i>[BURAYA 1. EKRAN GÖRÜNTÜSÜNÜ YAPIŞTIRIN]</i></p>

    <p><b>b) Ekran Koruyucu Ayarlama:</b><br>
    Başlat > "Ekran Koruyucu" > Baloncuklar seçildi ve süre ayarlandı.<br>
    <i>[BURAYA 2. EKRAN GÖRÜNTÜSÜNÜ YAPIŞTIRIN]</i></p>

    <p><b>c) Yeni Kullanıcı Hesabı (Yerel):</b><br>
    Ayarlar > Hesaplar > Aile ve Diğer Kullanıcılar > Hesap Ekle > "Microsoft hesabı olmayan kullanıcı" seçeneği ile yapıldı.<br>
    <i>[BURAYA 3. EKRAN GÖRÜNTÜSÜNÜ YAPIŞTIRIN]</i></p>

    <h1>5. Sunucu (Server) İşletim Sistemi</h1>
    <p><b>Tanım:</b> Bireysel kullanım için değil; ağ üzerindeki binlerce bilgisayara hizmet vermek (Web, Veritabanı, Dosya) için tasarlanmış, 7/24 kapanmayan sistemlerdir.</p>
    <p><b>Güncel Örnek (Cloud Gaming):</b> Sunucu sistemlerinin gücünü en iyi anlatan örnek <b>GeForce Now</b> gibi sistemlerdir. Evimizdeki bilgisayarın donanımı zayıf olsa bile, uzaktaki güçlü bir sunucu işletim sistemi oyunu çalıştırır ve görüntüyü bize aktarır. Bu, sunucunun donanım gücünü paylaştırmasıdır.</p>

    <h1>6. Açık Kaynak Kod Felsefesi ve Pardus</h1>
    <p><b>Açık Kaynak vs. Kapalı Kaynak (Öğrenci Yorumu):</b><br>
    Açık kaynak gelişime açıktır. Linux, kullanıcılar sayesinde sistemini güçlendirir, yani <span class="highlight">HALKLA ÇALIŞIR</span>. Ancak Microsoft gibi şirketler kullanıcıyı bir <span class="highlight">FİNANSAL KAYNAK</span> olarak görür, sistemi kendileri geliştirir ve kullanıcıya tam müdahale izni vermez.</p>

    <p><b>Pardus ve Milli Güvenlik (Öğrenci Yorumu):</b><br>
    Pardus bir tercih değil zorunluluktur. Yabancı şirketler ülkemizdeki internete bağlı her veriye erişebiliyor. Verilerimiz dışarıdaki bir şirkete bağlı olunca, onlar <span class="highlight">BU GÜCÜ KÖTÜYE KULLANABİLİR</span>. Siber egemenlik için şeffaf olan Pardus şarttır.</p>
    
    <p><b>Teknik Bilgi (GNU/GPL):</b> Linus Torvalds'ın başlattığı bu akım, GPL lisansı ile korunur. Bu lisans, yazılımın kodlarının incelenebilmesini, değiştirilebilmesini ve özgürce dağıtılabilmesini garanti altına alır. Kodlar kapatılamaz.</p>
    <p><b>Kurulum Raporu:</b> Henüz kurulum yapılmamıştır.</p>

    <h1>7. Windows Kurulum Deneyimi</h1>
    <p><b>Yöntem:</b> Rufus ve Temiz Kurulum.</p>
    <ol>
        <li><b>Hazırlık:</b> <b>Rufus</b> programı kullanılarak Windows 10 ISO dosyası bir USB belleğe yazdırıldı.</li>
        <li><b>Boot:</b> Bilgisayar yeniden başlatılıp BIOS menüsünden USB bellek 1. sıraya alındı.</li>
        <li><b>Disk Bölümleme:</b> Kurulum ekranında "Her şeyi sıfırla" mantığıyla eski disk bölümleri silindi ve temiz bir kurulum yapıldı.</li>
        <li><b>Alternatif:</b> BIOS ile uğraşmak istemeyenler için Microsoft'un kendi "Bu bilgisayarı sıfırla" aracı da kullanılabilir.</li>
    </ol>

    <h1>8. Hayali İşletim Sistemi: Chameleon OS (Bukalemun)</h1>
    <p><b>Felsefe:</b> Mevcut sistemler (Windows, macOS) her şeyi aynı anda yapmaya çalıştığı için hantaldır. <b>Chameleon OS</b>, kullanıcının o anki amacına göre donanım yapısını değiştiren modüler bir sistemdir.</p>
    <ul>
        <li><b>Yazılımcı Modu:</b> Ekran kartı gücünü keser, fanları susturur, tüm gücü işlemciye ve RAM'e verir (Compile hızı artar).</li>
        <li><b>Oyun Konsolu Modu:</b> Masaüstünü ve arka plan servislerini tamamen siler, bilgisayarı sadece o oyunu çalıştıran bir konsola dönüştürür.</li>
        <li><b>Hayalet Modu:</b> İnternet gezintisinde kamera, mikrofon ve GPS modüllerini donanım seviyesinde kapatır.</li>
    </ul>

    <h1>9. Süreç (Process) Analizi</h1>
    <p><b>Analiz Edilen Sistem:</b> Windows 10/11 - <b>Kullanıcı:</b> ali<br>
    <i>(Görev Yöneticisi ekran görüntüsünden alınan gerçek verilerdir)</i></p>
    
    <table>
        <tr>
            <th>Süreç Adı</th>
            <th>PID</th>
            <th>Durum / CPU</th>
            <th>Bellek (RAM)</th>
            <th>Analiz</th>
        </tr>
        <tr>
            <td>Sistem Boşta İşlemi</td>
            <td>0</td>
            <td>%94 (Boşta)</td>
            <td>8 K</td>
            <td>İşlemcinin %94'ünün boşta olduğunu gösterir. Bilgisayar yorulmuyor.</td>
        </tr>
        <tr>
            <td>MsMpEng.exe</td>
            <td>4172</td>
            <td>%00</td>
            <td>95.604 K</td>
            <td><b>Windows Defender:</b> Sistem güvenliği için en çok RAM'i (95 MB) bu harcıyor.</td>
        </tr>
        <tr>
            <td>chrome.exe</td>
            <td>6576</td>
            <td>%01</td>
            <td>49.636 K</td>
            <td><b>Google Chrome:</b> Tarayıcı açık olduğu için kaynak tüketiyor.</td>
        </tr>
        <tr>
            <td>explorer.exe</td>
            <td>7004</td>
            <td>%01</td>
            <td>28.728 K</td>
            <td><b>Windows Gezgini:</b> Masaüstü ve klasör yapısını yönetiyor.</td>
        </tr>
        <tr>
            <td>Taskmgr.exe</td>
            <td>17796</td>
            <td>%03</td>
            <td>24.864 K</td>
            <td><b>Görev Yöneticisi:</b> Şu an bu listeyi görmemizi sağlayan program.</td>
        </tr>
    </table>

    </body>
    </html>
    """

    # Dosyayı kaydet (.doc uzantısı ile)
    filename = "Odev_Tam_Surum.doc"
    with open(filename, "w", encoding="utf-8") as f:
        f.write(html_content)
    
    print(f"BAŞARILI! '{filename}' masaüstüne oluşturuldu.")
    print("NOT: Dosyayı açarken Word 'Dosya biçimi uzantıyla eşleşmiyor' uyarısı verecektir. 'EVET' diyerek açın.")

if __name__ == "__main__":
    create_full_homework()
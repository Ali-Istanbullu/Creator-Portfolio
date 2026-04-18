import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

# Belge oluşturma
doc = docx.Document()

# Başlık ve alt başlıklar için stil ayarları
style_title = doc.styles['Title']
font_title = style_title.font
font_title.name = 'Arial'
font_title.size = Pt(18)

style_heading1 = doc.styles['Heading 1']
font_heading1 = style_heading1.font
font_heading1.name = 'Arial'
font_heading1.size = Pt(14)
font_heading1.bold = True

style_heading2 = doc.styles['Heading 2']
font_heading2 = style_heading2.font
font_heading2.name = 'Arial'
font_heading2.size = Pt(12)
font_heading2.bold = True

# --- Hafta 1 ---
doc.add_heading('Hafta 1', level=1)

# --- Senaryo ---
doc.add_heading('Senaryo', level=2)
p_senaryo = doc.add_paragraph('Bir üniversite kütüphanesi sistemi tasarladığınızı düşünün. Bu sistemde üç temel varlık bulunmaktadır:')

# Varlık Tablosu
table_varlik = doc.add_table(rows=4, cols=2)
table_varlik.style = 'Table Grid'

# Başlık satırını doldurma
hdr_cells = table_varlik.rows[0].cells
hdr_cells[0].text = 'Varlık'
hdr_cells[1].text = 'Açıklama'

# Veri satırlarını doldurma (örnek olarak ilk satır)
row_cells_1 = table_varlik.rows[1].cells
row_cells_1[0].text = 'Kitap'
row_cells_1[1].text = 'Kütüphanede bulunan her kitap'

row_cells_2 = table_varlik.rows[2].cells
row_cells_2[0].text = 'Üye'
row_cells_2[1].text = 'Kütüphaneden kitap ödünç alan öğrenci veya akademisyen'

row_cells_3 = table_varlik.rows[3].cells
row_cells_3[0].text = 'Kütüphaneci'
row_cells_3[1].text = 'Sistemi yöneten görevli'


# --- Görev 1 - Sınıfları Tanımlayın ---
doc.add_heading('Görev 1 — Sınıfları Tanımlayın', level=2)
doc.add_paragraph('Her varlık için aşağıdaki tabloyu doldurun.')

# Kitap Sınıfı Tablosu
doc.add_heading('Kitap Sınıfı', level=3)
table_kitap_sinifi = doc.add_table(rows=4, cols=2)
table_kitap_sinifi.style = 'Table Grid'
hdr_cells = table_kitap_sinifi.rows[0].cells
hdr_cells[0].text = 'Özellik (State)'
hdr_cells[1].text = 'Davranış (Behavior)'

# Üye Sınıfı Tablosu
doc.add_heading('Üye Sınıfı', level=3)
table_uye_sinifi = doc.add_table(rows=4, cols=2)
table_uye_sinifi.style = 'Table Grid'
hdr_cells = table_uye_sinifi.rows[0].cells
hdr_cells[0].text = 'Özellik (State)'
hdr_cells[1].text = 'Davranış (Behavior)'

# Kütüphaneci Sınıfı Tablosu
doc.add_heading('Kütüphaneci Sınıfı', level=3)
table_kutuphaneci_sinifi = doc.add_table(rows=4, cols=2)
table_kutuphaneci_sinifi.style = 'Table Grid'
hdr_cells = table_kutuphaneci_sinifi.rows[0].cells
hdr_cells[0].text = 'Özellik (State)'
hdr_cells[1].text = 'Davranış (Behavior)'


# --- Görev 2 - Nesneleri Somutlaştırın ---
doc.add_heading('Görev 2 — Nesneleri Somutlaştırın', level=2)
doc.add_paragraph('Kitap sınıfından 3 farklı nesne örneği üretin. Yani 3 farklı, somut, gerçek bir kitap hayal edin ve özelliklerini doldurun.')

# Nesne Örneği Tablosu
table_nesneler = doc.add_table(rows=4, cols=4)
table_nesneler.style = 'Table Grid'

# Başlık satırını doldurma
hdr_cells = table_nesneler.rows[0].cells
hdr_cells[0].text = 'Nesne'
hdr_cells[1].text = 'Özellik 1 (ör. başlık)'
hdr_cells[2].text = 'Özellik 2 (ör. yazar)'
hdr_cells[3].text = 'Özellik 3 (ör. yıl)'

# Veri satırlarını doldurma
table_nesneler.rows[1].cells[0].text = 'Kitap 1'
table_nesneler.rows[2].cells[0].text = 'Kitap 2'
table_nesneler.rows[3].cells[0].text = 'Kitap 3'


# --- Görev 3 - Düşünce Soruları ---
doc.add_heading('Görev 3 — Düşünce Soruları', level=2)
doc.add_paragraph('Aşağıdaki soruları kendi cümlelerinizle kısaca cevaplayın.')

# Soru 1
doc.add_heading('Soru 1:', level=3)
doc.add_paragraph('Kitap sınıfı mı, yoksa "Türkiye\'de 1984 yılında basılmış, 320 sayfalık \'Suç ve Ceza\' adlı kitap" mı bir nesnedir? Neden?')
doc.add_paragraph('Cevabınız: ')
doc.add_paragraph('')

# Soru 2
doc.add_heading('Soru 2:', level=3)
doc.add_paragraph('Kütüphaneci ve Üye sınıfları arasında ortak özellikler var mı? Bu ortak özellikler sizi ne düşündürüyor? (İpucu: Kalıtım kavramını hatırlayın — ilerleyen haftalarda göreceğiz!)')
doc.add_paragraph('Cevabınız: ')
doc.add_paragraph('')

# Soru 3
doc.add_heading('Soru 3:', level=3)
doc.add_paragraph('Aynı sınıftan üretilen iki nesne birbirinden farklı olabilir mi? Kitap örneği üzerinden açıklayın.')
doc.add_paragraph('Cevabınız: ')
doc.add_paragraph('')

# Belgeyi kaydet
doc.save('Hafta1_Odevi.docx')
print("Word belgesi 'Hafta1_Odevi.docx' olarak oluşturuldu.")
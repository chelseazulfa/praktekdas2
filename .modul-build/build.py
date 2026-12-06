from pathlib import Path
import sys, types, json, importlib.util
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parent.parent
# Hanya pengujian fungsi analisis; antarmuka Streamlit tidak dijalankan.
for name in ['streamlit','streamlit.runtime','streamlit.runtime.scriptrunner']:
    sys.modules[name]=types.ModuleType(name)
sys.modules['streamlit.runtime.scriptrunner'].get_script_run_ctx=lambda **kwargs: None
spec=importlib.util.spec_from_file_location('analyst_module',ROOT/'analyst.py')
app=importlib.util.module_from_spec(spec);spec.loader.exec_module(app)
results=[app.analyze(i) for i in ['A01','A02']]
(ROOT/'.modul-build/results.json').write_text(json.dumps(results,indent=2,ensure_ascii=False),encoding='utf-8')
doc=Document(); sec=doc.sections[0]
sec.page_width=Inches(8.5);sec.page_height=Inches(11)
sec.top_margin=sec.bottom_margin=sec.left_margin=sec.right_margin=Inches(1)
for style in doc.styles:
    if style.type in (1,2):
        style.font.name='Times New Roman'
        style.font.color.rgb=RGBColor(0,0,0)
        for el in style.element.xpath('.//w:rFonts'):
            for k in ['asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme']:
                el.attrib.pop(qn('w:'+k),None)
normal=doc.styles['Normal'];normal.font.size=Pt(12)
normal.paragraph_format.line_spacing=1.1;normal.paragraph_format.space_after=Pt(6)
for n,size in [('Title',19),('Heading 1',15),('Heading 2',13)]:
    doc.styles[n].font.size=Pt(size)
    doc.styles[n].paragraph_format.keep_with_next=True
for border in doc.styles['Title'].element.xpath('./w:pPr/w:pBdr'):
    border.getparent().remove(border)
footer=sec.footer.paragraphs[0];footer.alignment=1
field=OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE');footer._p.append(field)
doc.core_properties.title='Modul Aplikasi Analyst Perkuliahan'
doc.core_properties.subject='Pembuatan, penggunaan, dan interpretasi analyst.py'
doc.core_properties.author=''
def p(s):doc.add_paragraph(s)
def h(s):doc.add_heading(s,2)
def page(title):
    if doc.paragraphs:doc.add_page_break()
    doc.add_heading(title,1)
def code(s):
    for line in s.splitlines():
        x=doc.add_paragraph();x.paragraph_format.space_after=Pt(0)
        x.paragraph_format.line_spacing=1
        r=x.add_run(line);r.font.size=Pt(10)
def table(headers,rows):
    t=doc.add_table(rows=1, cols=len(headers));t.autofit=False
    for c,x in zip(t.rows[0].cells,headers):c.text=str(x)
    rep=OxmlElement('w:tblHeader');t.rows[0]._tr.get_or_add_trPr().append(rep)
    for row in rows:
        for c,x in zip(t.add_row().cells,row):c.text=str(x)
    for ri,row in enumerate(t.rows):
        for c in row.cells:
            for para in c.paragraphs:
                para.paragraph_format.space_after=Pt(4)
                for r in para.runs:r.font.size=Pt(10)
            if ri==0:
                sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'E7E6E6');c._tc.get_or_add_tcPr().append(sh)
                for r in c.paragraphs[0].runs:r.bold=True
    borders=OxmlElement('w:tblBorders')
    for edge in ['top','left','bottom','right','insideH','insideV']:
        e=OxmlElement('w:'+edge);e.set(qn('w:val'),'single');e.set(qn('w:sz'),'4');e.set(qn('w:color'),'D9D9D9');borders.append(e)
    t._tbl.tblPr.append(borders)

doc.add_heading('Modul Aplikasi Analyst Perkuliahan',0)
p('Panduan pembuatan, penggunaan, dan pembacaan hasil analyst.py')
p('Modul pembelajaran berbasis kode dan data proyek yang tersedia pada 6 Desember 2026.')
h('Tujuan modul')
p('Setelah mempelajari modul ini, pembaca dapat menyiapkan data Excel, menjelaskan algoritma prediksi, menjalankan aplikasi Streamlit, menggunakan pertanyaan dengan Ollama, membaca bukti analisis, serta menilai keterbatasan hasilnya.')
h('Gambaran aplikasi')
p('Analyst Perkuliahan memperkirakan kategori kelulusan mahasiswa aktif dari Kehadiran, Tugas, dan UTS. Aplikasi membandingkan ketiga nilai tersebut dengan data historis, mengambil tiga data yang paling dekat, lalu menentukan kategori berdasarkan suara terbanyak.')
p('Perhitungan dilakukan secara lokal di Python. Ollama bersifat opsional dan digunakan untuk mengelompokkan maksud pertanyaan. Angka prediksi dan saran tetap berasal dari aturan dalam kode.')
h('Dasar penyusunan')
p('Sumber utama: analyst.py, Perkuliahan.xlsx, readme perkuliahananalyst.txt, serta empat trace JSON bertanggal 3 Desember 2026. Contoh numerik dalam modul dihitung ulang dari workbook saat penyusunan. Uraian pembuatan merupakan rekonstruksi langkah implementasi dari kode saat ini, bukan catatan kronologis pengembangan asli.')
p('Istilah pesan yang digunakan mengikuti kode terbaru: “data historis”. Nama kunci JSON tetangga dipertahankan karena merupakan struktur internal aplikasi.')

page('Daftar isi dan alur belajar')
chapters=['1. Kebutuhan dan rancangan aplikasi','2. Menyiapkan lingkungan kerja','3. Menyiapkan data Excel','4. Alur dan struktur program','5. Membaca dan memvalidasi data','6. Algoritma KNN dan contoh perhitungan','7. Hasil mahasiswa dan evaluasi','8. Aturan dukungan belajar','9. Pertanyaan dan integrasi Ollama','10. Antarmuka dan cara penggunaan','11. JSON dan penelusuran bukti','12. Pengujian dan penanganan masalah','13. Pengembangan dan keterbatasan','14. Praktikum dan penilaian','Lampiran: peta kode dan glosarium']
for x in chapters:p(x)
p('Urutan belajar: pahami rancangan dan data; lakukan instalasi; telusuri perhitungan; jalankan antarmuka; baca hasil dan bukti; kemudian kerjakan praktikum. Judul bab menggunakan gaya Heading Word sehingga dapat ditelusuri melalui Navigation Pane.')

page(chapters[0])
h('Masalah yang dijawab')
p('Data nilai dapat membantu dosen atau mahasiswa melihat pola hasil belajar. Aplikasi mengubah tiga indikator menjadi perkiraan kategori, menunjukkan data pembanding, memberi usulan diskusi belajar, serta memperlihatkan kecocokan prediksi pada data uji.')
table(['Masukan','Proses','Keluaran'],[
['ID mahasiswa aktif','Pemilihan baris Aktif','Profil Kehadiran, Tugas, UTS'],
['Data Historis','KNN k=3 dengan jarak Manhattan','Prediksi Lulus atau Belum lulus'],
['Data Uji','Prediksi dibanding label aktual','Jumlah kecocokan dan tabel uji'],
['Pertanyaan dan model opsional','Klasifikasi intent oleh Ollama','Pilihan bagian jawaban'],
['Workbook dan hasil','Penyusunan trace','JSON dengan bukti dan hash berkas']])
h('Keputusan desain')
p('Streamlit dipakai sebagai antarmuka web. openpyxl membaca Excel tanpa memerlukan Excel yang sedang terbuka. Fungsi analyze memusatkan logika analisis, sedangkan main menyusun tampilan. Modul standar Python menangani JSON, hash SHA-256, akses HTTP, dan peluncuran proses Streamlit.')
p('Tidak ada proses pelatihan berbobot atau penyimpanan model KNN ke berkas. Setiap pemanggilan analyze membaca data dan menghitung kembali jarak terhadap seluruh baris Historis. Tidak ada database, autentikasi, pengeditan Excel, atau prediksi nilai akhir numerik dalam implementasi ini.')
h('Tahap pembuatan yang dapat diikuti')
p('Tentukan tujuan dan batas analisis; susun tiga sheet Excel; bangun pembaca dan validasi; buat label serta fungsi prediksi; tambahkan evaluasi dan saran; susun trace; integrasikan intent Ollama; bangun antarmuka; lalu periksa hasil dengan perhitungan manual.')

page(chapters[1])
h('Berkas dan dependensi')
p('Letakkan analyst.py dan Perkuliahan.xlsx pada folder yang sama. README berisi petunjuk singkat menjalankan aplikasi. Trace JSON adalah arsip hasil; berkas tersebut tidak dibaca sebagai data prediksi.')
table(['Komponen','Kegunaan'],[['Python','Menjalankan kode dan dependensi'],['streamlit','Antarmuka web, form, tabel, session state, unduhan'],['openpyxl','Membaca workbook .xlsx'],['Ollama, opsional','Layanan lokal untuk memilih intent pertanyaan']])
h('Langkah pemasangan di PowerShell')
p('Buka terminal pada folder proyek. Buat lingkungan virtual agar paket proyek terpisah. Perintah berikut adalah prosedur pemasangan untuk pembaca; pemasangan tidak dilakukan oleh penyusunan modul ini.')
code('python -m venv .venv\n.\\.venv\\Scripts\\python.exe -m pip install streamlit openpyxl\n.\\.venv\\Scripts\\python.exe analyst.py')
p('Alternatif peluncuran langsung melalui Streamlit:')
code('.\\.venv\\Scripts\\python.exe -m streamlit run analyst.py')
p('Buka alamat lokal yang dicetak terminal. Hentikan server menggunakan Ctrl+C di terminal. Skrip tidak memerlukan aktivasi lingkungan virtual apabila executable Python dipanggil dengan jalur seperti contoh.')
h('Persiapan Ollama bila diperlukan')
p('Pasang Ollama sesuai sistem operasi, pastikan perintah ollama tersedia, lalu unduh model yang namanya sama dengan pengaturan aplikasi. Kode mengisi nama awal qwen2.5:1.5b; ketersediaan model dan kebutuhan perangkat perlu diperiksa pada lingkungan pengguna.')
code('ollama pull qwen2.5:1.5b\nollama list')
p('Layanan harus dapat diakses pada localhost:11434. Jika belum berjalan, jalankan layanan Ollama, misalnya melalui ollama serve. Mode lokal tanpa Ollama tetap menyediakan seluruh ringkasan analisis.')

page(chapters[2])
h('Struktur wajib workbook')
p('Nama berkas harus Perkuliahan.xlsx, dengan sheet Historis, Uji, dan Aktif. Gunakan header persis seperti berikut, pada baris pertama, serta susunan kolom yang sama agar referensi sumber A:D dan A:E tepat.')
table(['Sheet','Kolom sesuai urutan','Peran'],[['Historis','ID, Kehadiran, Tugas, UTS, NilaiAkhir','Pembanding untuk prediksi'],['Uji','ID, Kehadiran, Tugas, UTS, NilaiAkhir','Pemeriksaan hasil pada data terpisah'],['Aktif','ID, Kehadiran, Tugas, UTS','Mahasiswa yang dianalisis']])
p('Nilai indikator dan NilaiAkhir harus berupa angka 0 sampai 100. Kehadiran diasumsikan sudah dinyatakan pada skala tersebut, bukan jumlah pertemuan mentah. ID wajib terisi dan unik pada gabungan seluruh sheet; gunakan teks dengan awalan H, U, dan A secara konsisten.')
h('Isi workbook yang disediakan')
book=load_workbook(ROOT/'Perkuliahan.xlsx',data_only=True)
for name in book.sheetnames:
    rows=list(book[name].values);h(name);table(rows[0],rows[1:])
book.close()

page(chapters[3])
h('Alur eksekusi')
p('Peluncuran → pemeriksaan konteks Streamlit → main → pembacaan ID Aktif → pemilihan mahasiswa → analyze → validasi workbook → prediksi dan evaluasi → tampilan hasil → pertanyaan opsional → unduhan JSON.')
table(['Bagian','Tanggung jawab'],[['fail(message)','Menghentikan analisis dengan ValueError yang informatif.'],['parse_intent(raw)','Membaca JSON respons model dan memeriksa kategori intent.'],['analyze(student_id, model, question)','Membaca data, menghitung bukti, memilih jawaban, mengembalikan trace.'],['main()','Membentuk halaman dan sidebar, menerima input, menampilkan hasil.'],['Blok __main__','Meluncurkan Streamlit bila skrip dijalankan dengan Python biasa.']])
h('Mengapa python analyst.py membuka aplikasi web')
p('get_script_run_ctx memeriksa apakah kode sudah berjalan dalam konteks Streamlit. Jika belum, subprocess.run memanggil interpreter yang sama melalui sys.executable dengan argumen -m streamlit run dan jalur skrip. Bila konteks sudah tersedia, main dijalankan.')
h('Pemisahan perhitungan dan tampilan')
p('analyze mengembalikan dictionary; fungsi ini tidak menggambar komponen antarmuka. main menggunakan hasilnya untuk menampilkan metrik, prediksi, saran, tabel bukti, dan tombol unduhan. Pola tersebut memudahkan pemeriksaan perhitungan terpisah dari browser.')
h('Pemanggilan melalui Python')
code('from analyst import analyze\ntrace = analyze("A02")\nprint(trace["bukti"]["prediksi"]["teks"])')
p('Pemanggilan ini tetap memerlukan paket streamlit karena modul mengimpornya. Parameter model bernilai None menghasilkan ringkasan lokal. Parameter question disimpan dalam trace, tetapi tanpa model pertanyaan tidak mengubah pilihan bagian jawaban.')

page(chapters[4])
h('Membaca Excel')
p('Jalur workbook ditentukan dari lokasi analyst.py melalui Path(__file__).resolve().with_name(...), bukan dari direktori terminal. load_workbook memakai read_only=True untuk pembacaan serta data_only=True untuk mengambil nilai tersimpan dari sel formula.')
p('Fungsi read di dalam analyze mengambil header, melewati baris yang seluruh selnya kosong, lalu memasangkan header dan nilai menjadi dictionary. Setiap baris diberi sumber seperti Historis!A3:E3 untuk membantu penelusuran. Workbook ditutup melalui finally meskipun pembacaan gagal.')
h('Validasi yang tersedia')
table(['Pemeriksaan','Perilaku'],[['Rentang nilai','Kehadiran, Tugas, UTS, serta NilaiAkhir pada Historis/Uji harus numerik 0–100.'],['Jumlah data','Minimal tiga data Historis dan satu data Uji.'],['ID','Seluruh ID harus terisi dan tidak berulang antarsheet.'],['Aktif','Harus berisi setidaknya satu mahasiswa.'],['ID pilihan','Dicocokkan dengan bentuk teks ID pada sheet Aktif.']])
p('Jika student_id bernilai None saat analyze dipanggil langsung, mahasiswa Aktif pertama dipilih dan pemberitahuan dicetak ke terminal. Pada antarmuka, pilihan ID berasal dari selectbox sehingga biasanya sudah terisi.')
h('Hal yang perlu diperhatikan')
p('openpyxl tidak menghitung formula. Sel formula yang belum mempunyai hasil tersimpan dapat terbaca sebagai None dan gagal validasi. Gunakan nilai angka langsung atau hitung dan simpan workbook terlebih dahulu dalam aplikasi spreadsheet.')
p('Kode tidak melakukan pemeriksaan skema lengkap sebelum mengakses kolom; header atau sheet yang salah dapat memunculkan KeyError. Validasi numerik juga bukan audit mutu data: secara Python, boolean termasuk int. Pembaca perlu memastikan data memang angka nilai yang masuk akal, bukan TRUE/FALSE.')
p('Gunakan ID teks yang konsisten. Campuran tipe ID dapat menimbulkan masalah pengurutan jika jarak seri. Header sesuai urutan juga diperlukan karena penanda sumber ditulis dengan rentang kolom tetap.')

page(chapters[5])
h('Label dan jarak')
p('KNN (K-Nearest Neighbors) menentukan kelas dari data pembanding terdekat. Pada aplikasi ini k=3. Label historis adalah Lulus bila NilaiAkhir ≥60, dan Belum lulus bila lebih kecil dari 60. NilaiAkhir tidak masuk ke perhitungan jarak.')
code('jarak = |Kehadiran_h − Kehadiran_a|\n      + |Tugas_h − Tugas_a| + |UTS_h − UTS_a|')
p('Rumus tersebut disebut jarak Manhattan. Semua indikator memiliki bobot sama dan tidak dinormalisasi lagi. Jarak lebih kecil menunjukkan nilai ketiga indikator lebih dekat, bukan kesamaan penyebab atau kondisi pribadi.')
h('Contoh A02: Kehadiran 88, Tugas 79, UTS 74')
r=results[1];near=r['bukti']['prediksi']['tetangga']
table(['ID','Selisih K, T, U','Jarak','Nilai akhir','Label'],[[x['ID'],', '.join(map(str,x['selisih'])),x['jarak'],x['NilaiAkhir'],x['label']] for x in near])
p('Untuk H02: |85−88| + |75−79| + |70−74| = 3 + 4 + 4 = 11. H01 memiliki jarak 14 dan H03 memiliki jarak 26. Ketiganya memiliki NilaiAkhir minimal 60 sehingga ketiga suara adalah Lulus.')
h('Pemilihan dan suara mayoritas')
code('nearest = sorted(pool,\n    key=lambda r: (r["jarak"], r["ID"]))[:3]\nvotes = sum(r["label"] == "Lulus" for r in nearest)')
p('Urutkan jarak dari terkecil; bila sama, gunakan urutan ID. Ambil tiga baris pertama. Jika minimal dua berlabel Lulus, hasil Lulus; jika nol atau satu, hasil Belum lulus. Semua suara memiliki bobot sama, termasuk ketika jaraknya berbeda jauh.')
p('Pesan “3 dari 3 data historis lulus” menjelaskan label tiga data yang dipilih. Angka tersebut bukan probabilitas 100% atau jaminan mahasiswa aktif akan lulus.')

page(chapters[6])
h('Hasil dua mahasiswa aktif')
table(['ID','Kehadiran / Tugas / UTS','Prediksi','Suara lulus'],[[r['id'],' / '.join(str(r['bukti']['profil']['sumber'][f]) for f in ['Kehadiran','Tugas','UTS']),r['bukti']['prediksi']['teks'].split('.')[0],str(r['bukti']['prediksi']['suara_lulus'])+' dari 3'] for r in results])
for r in results:
    p(r['id']+': '+r['bukti']['prediksi']['teks']+' '+r['bukti']['dukungan']['teks'])
h('Dasar A01')
table(['Data historis','Jarak','Nilai akhir','Label'],[[x['ID'],x['jarak'],x['NilaiAkhir'],x['label']] for x in results[0]['bukti']['prediksi']['tetangga']])
p('A01 hanya memperoleh satu suara Lulus sehingga hasilnya Belum lulus. Hasil tersebut adalah sinyal untuk diskusi pendampingan berdasarkan pola data, bukan keputusan akademik resmi.')
h('Evaluasi pada sheet Uji')
checks=results[0]['bukti']['evaluasi']['hasil']
table(['ID','Prediksi','Aktual','Cocok'],[[x['id'],x['prediksi'],x['aktual'],'Ya' if x['prediksi']==x['aktual'] else 'Tidak'] for x in checks])
p('Tiga dari empat prediksi cocok: 3 ÷ 4 × 100% = 75%. Aplikasi menampilkan jumlah kecocokan, sedangkan persentase 75% merupakan penjabaran dalam modul ini. Hasil evaluasi sama untuk A01 dan A02 karena memakai Historis dan Uji yang sama.')
p('U03 diprediksi Lulus meskipun aktualnya Belum lulus; ini adalah contoh kesalahan prediksi. Empat kasus uji terlalu sedikit untuk menyimpulkan kinerja pada seluruh mahasiswa. Evaluasi ini bukan validasi silang, bukan ukuran kepastian individu, dan bukan bukti hubungan sebab akibat.')

page(chapters[7])
h('Bagaimana saran dibuat')
p('Saran dukungan tidak dibuat oleh LLM dan tidak diambil dari label hasil prediksi. Kode memilih indikator paling rendah pada profil mahasiswa, lalu memakai kalimat saran yang sudah ditentukan dalam dictionary actions.')
table(['Indikator terendah','Pesan usulan diskusi'],[['Kehadiran','Diskusikan hambatan mengikuti perkuliahan.'],['Tugas','Tinjau satu tugas dan rubriknya bersama dosen.'],['UTS','Bahas kembali soal UTS yang belum dikuasai.']])
code('low = min(features, key=lambda c: student[c])')
p('features berurutan Kehadiran, Tugas, UTS. Jika nilainya sama dan merupakan nilai minimum, min memilih indikator pertama dalam urutan tersebut. Misalnya Kehadiran=60, Tugas=60, UTS=70 menghasilkan saran Kehadiran.')
h('Contoh dari workbook')
p('A01 mempunyai nilai 72, 57, dan 52. UTS paling rendah sehingga saran mengarah ke pembahasan soal UTS. A02 mempunyai nilai 88, 79, dan 74; UTS juga paling rendah sehingga sarannya sama, walaupun prediksi kelulusan berbeda.')
h('Cara menggunakan saran')
p('Jadikan saran sebagai pembuka diskusi. Untuk UTS, mahasiswa dapat membawa contoh soal, menunjukkan langkah yang belum dipahami, lalu menyepakati latihan bersama dosen. Untuk tugas, pembahasan dapat menggunakan rubrik dan contoh pekerjaan. Untuk kehadiran, tanyakan hambatan secara langsung tanpa menyimpulkannya dari angka.')
p('Usulan tindak lanjut tersebut merupakan panduan penggunaan modul. Aplikasi sendiri hanya menampilkan satu kalimat saran, tidak membuat jadwal, tidak menghubungi dosen, dan tidak memantau keberhasilan pendampingan.')
h('Batas interpretasi')
p('Nilai paling rendah belum tentu menunjukkan kebutuhan paling mendesak. Perbedaan kesulitan penilaian, konteks kelas, atau kondisi mahasiswa tidak tersedia dalam tiga kolom tersebut. Gunakan penilaian manusia dan informasi tambahan sebelum menentukan tindakan.')

page(chapters[8])
h('Peran model bahasa')
p('Jika Ollama diaktifkan, analyze mengirim prompt pengelompokan pertanyaan melalui HTTP POST ke http://localhost:11434/api/chat. Payload berisi nama model, messages, stream=False, format="json", dan temperature=0. Batas waktu permintaan adalah 120 detik.')
p('Prompt yang dibangun kode berisi instruksi kategori dan teks pertanyaan. Kode tidak memasukkan tabel nilai atau seluruh bukti ke prompt. Pengguna tetap perlu menghindari menulis informasi pribadi yang tidak diperlukan dalam pertanyaan.')
table(['Intent','Contoh pertanyaan','Bukti yang dijawab'],[['prediksi','Bagaimana prediksi kelulusan saya?','profil, prediksi'],['dukungan','Apa saran belajar saya?','profil, dukungan'],['evaluasi','Bagaimana kinerja model?','evaluasi'],['sebab','Apa penyebab pribadi saya gagal?','batas'],['lain','Bagaimana cuaca hari ini?','Tidak ada; di luar cakupan']])
h('Pemeriksaan respons')
code('{"intent":"prediksi"}')
p('parse_intent memanggil json.loads, memastikan objek dictionary dan intent berupa string, mengubahnya menjadi huruf kecil, lalu memeriksa dengan ekspresi reguler. Kategori selain lima nilai yang didukung ditolak. Kode juga menoleransi akhiran “untuk ...”, misalnya “prediksi untuk mahasiswa”, untuk menghadapi variasi respons model kecil.')
p('Jika kategori valid, aplikasi mengambil kalimat yang sudah ada dalam bukti. LLM tidak menulis ulang angka atau menghasilkan uraian bebas. Pengaturan temperature=0 mengurangi variasi keluaran, tetapi bukan jaminan bahwa pengelompokan selalu benar.')
h('Perbedaan mode')
p('Tanpa model, jawaban selalu mencakup profil, prediksi, dukungan, dan evaluasi, apa pun pertanyaannya. Dengan model, bagian jawaban mengikuti intent. Perhitungan seluruh bukti tetap dilakukan sebelum pemilihan jawaban. Tampilan hasil utama tetap menyediakan prediksi dan saran lokal.')

page(chapters[9])
h('Urutan penggunaan')
for s in ['1. Jalankan analyst.py dengan interpreter yang memiliki dependensi dan buka alamat Streamlit dari terminal.','2. Pada sidebar, pilih ID mahasiswa dari sheet Aktif. Nilai Kehadiran, Tugas, dan UTS muncul sebagai tiga metrik.','3. Baca Hasil prediksi, usulan diskusi, dan keterangan batas analisis.','4. Buka “Dasar prediksi dan evaluasi” untuk melihat tiga data historis, selisih, jarak, label, serta hasil uji.','5. Isi kolom Pertanyaan lalu tekan “Analisis pertanyaan”. Jika ingin pemilihan jawaban sesuai maksud pertanyaan, aktifkan Ollama dan isi nama model yang tersedia.','6. Tekan “Unduh hasil analisis (JSON)” untuk menyimpan hasil.']:p(s)
h('Informasi di layar')
table(['Komponen','Makna'],[['Mahasiswa (ID)','Pilihan dari sheet Aktif; bukan input nilai manual.'],['Metrik nilai','Profil mahasiswa yang dipilih.'],['Hasil prediksi','Kategori dan jumlah suara Lulus dari tiga pembanding.'],['Tabel historis','Data pembanding beserta sumber dan jaraknya.'],['Tabel evaluasi','Prediksi dan label aktual per kasus Uji.'],['Form pertanyaan','Permintaan jawaban lokal atau penyaringan melalui intent.'],['Unduhan JSON','Trace terakhir yang sedang digunakan halaman.']])
h('Perilaku sesi dan unduhan')
p('Streamlit menjalankan ulang skrip ketika interaksi memerlukannya. Jawaban form disimpan di st.session_state.answer_trace. Jika kombinasi student_id, use_model, atau model berubah, jawaban tersimpan dihapus agar hasil lama tidak terbawa ke konteks baru.')
p('Sebelum form dikirim, tombol unduh memakai trace analisis lokal awal. Setelah form dikirim, trace diganti dengan hasil pertanyaan, termasuk status gagal atau di luar cakupan. Nama unduhan berbentuk analisis-A02.json. Tombol ini tidak otomatis menulis berkas trace ke folder proyek.')

page(chapters[10])
h('Struktur hasil analyze')
table(['Kunci','Isi dan fungsi'],[['id, berkas','ID aktif dan nama sumber Excel.'],['sha256','Sidik jari isi workbook saat analisis.'],['pertanyaan, model','Teks pertanyaan dan nama model, atau null untuk lokal.'],['aturan','Ringkasan KNN, jarak, pengurutan, dan ambang label.'],['bukti','Profil, prediksi, dukungan, evaluasi, batas.'],['status','Keadaan pemrosesan lokal atau pertanyaan.'],['jawaban','Daftar teks terpilih dan nama bukti asalnya.'],['respons_llm','Respons teks model, jika respons berhasil diambil.'],['jenis_error, detail','Informasi kegagalan koneksi atau respons, jika terjadi.']])
h('Status yang perlu dikenali')
table(['Status','Arti'],[['perhitungan_lokal','Analisis tanpa model; ringkasan lengkap.'],['terjawab','Intent valid dan mempunyai bagian jawaban.'],['di_luar_cakupan','Intent lain; daftar jawaban kosong.'],['gagal','Permintaan atau pengolahan respons model gagal.']])
h('Contoh membaca bukti')
code('trace["bukti"]["prediksi"]["suara_lulus"]  # A02: 3\ntrace["bukti"]["prediksi"]["tetangga"][0]["ID"]  # H02\ntrace["bukti"]["evaluasi"]["hasil"][2]["id"]  # U03')
p('Kunci internal tetangga menyimpan tiga data historis terpilih; istilah ini tidak mengubah pesan pengguna yang kini memakai “data historis”. selisih berurutan Kehadiran, Tugas, UTS; jarak adalah jumlah ketiganya; sumber menunjukkan lokasi baris workbook.')
p('SHA-256 membantu membedakan versi isi workbook. Hash bukan enkripsi, tanda tangan digital, atau pengganti salinan data sumber. Trace belum memuat waktu pembuatan, versi kode, maupun versi model. Arsip trace lama masih dapat mengandung pesan “tetangga historis”; arsip tidak otomatis diperbarui saat kode berubah.')

page(chapters[11])
h('Pemeriksaan fungsional yang dapat diulang')
table(['Skenario','Hasil yang diharapkan'],[['A01, tanpa Ollama','Belum lulus; 1 dari 3 data historis lulus.'],['A02, tanpa Ollama','Lulus; 3 dari 3 data historis lulus.'],['Evaluasi workbook contoh','U01, U02, U04 cocok; U03 tidak cocok.'],['Nilai -1 atau 101 pada salinan data','ValueError validasi rentang.'],['ID duplikat atau kosong','Validasi ID gagal.'],['Aktif kosong','Analisis dihentikan dengan pesan data kosong.'],['Ollama tidak tersedia','status gagal, jenis_error koneksi.'],['Respons intent tidak dikenal','status gagal, jenis_error respons.']])
p('Uji perubahan data pada salinan proyek agar sumber contoh tetap tersedia. Kasus Ollama bergantung pada layanan nyata; kegagalan klasifikasi dapat berbeda antar model.')
h('Penanganan masalah umum')
table(['Gejala','Langkah pemeriksaan'],[['ModuleNotFoundError','Pasang streamlit dan openpyxl pada interpreter yang dipakai menjalankan aplikasi.'],['Workbook tidak ditemukan','Pastikan nama dan lokasi Perkuliahan.xlsx sama dengan folder analyst.py.'],['Sheet atau kolom tidak terbaca','Cocokkan huruf besar, header, dan nama sheet.'],['Nilai formula kosong','Hitung dan simpan workbook atau gunakan angka langsung.'],['Ollama gagal','Periksa layanan lokal, port 11434, nama model, dan ollama list.'],['Jawaban tidak sesuai pertanyaan','Periksa respons_llm dalam JSON; coba pertanyaan yang lebih jelas.']])
p('Saat penyusunan, fungsi analisis lokal diperiksa ulang untuk A01 dan A02. Modul antarmuka Streamlit diganti stub hanya dalam skrip pemeriksaan agar perhitungan dapat dijalankan tanpa server. Ini memverifikasi hasil numerik, bukan tampilan browser atau koneksi Ollama. Kode aplikasi asli tidak diubah.')

page(chapters[12])
h('Keterbatasan implementasi saat ini')
p('Workbook contoh memiliki delapan data Historis dan empat data Uji. Ukuran tersebut sesuai demonstrasi, tetapi belum cukup untuk menyatakan model siap dipakai sebagai dasar keputusan akademik. Batas label 60 dan k=3 adalah aturan kode, bukan ketentuan akademik yang telah diverifikasi.')
p('Aplikasi belum memperhitungkan UAS, bobot penilaian mata kuliah, konteks semester, perubahan kurikulum, atau faktor pribadi. Prediksi adalah kategori, bukan nilai akhir atau probabilitas terkalibrasi. Saran berbasis indikator minimum juga belum mengevaluasi pengaruh suatu intervensi.')
p('Perhitungan tidak memakai normalisasi, pembobotan fitur, validasi silang, atau pencarian k terbaik. Tie jarak diputuskan oleh ID sehingga penggantian ID dapat memengaruhi baris terpilih saat batas pemilihan berjarak sama.')
h('Perbaikan yang dapat dikembangkan')
table(['Prioritas','Pengembangan yang disarankan'],[['Mutu data','Validasi header, tipe ID, angka non-boolean, dan skema sumber secara eksplisit.'],['Keandalan','Tangani error pada analyze yang dipanggil saat submit form; tambahkan pengujian integrasi.'],['Evaluasi','Perbanyak data uji yang representatif; tampilkan matriks kebingungan dan metrik per kelas.'],['Reproduksibilitas','Simpan waktu, versi kode, dependensi, model, dan salinan data sumber.'],['Kinerja','Pertimbangkan cache data dengan invalidasi ketika workbook berubah.'],['Penggunaan bersama','Rancang autentikasi, pembatasan akses, serta pengelolaan data mahasiswa sebelum penyebaran.']])
h('Perbedaan kemampuan dan usulan')
p('Seluruh butir pengembangan di atas adalah rekomendasi, bukan fitur yang sudah tersedia. Dalam main, analisis awal memiliki penanganan error, sedangkan pemanggilan analyze pada submit form belum dibungkus penanganan error data serupa. Perubahan workbook saat sesi berjalan dapat menyebabkan error pada jalur tersebut.')

page(chapters[13])
h('Praktikum 1: menjalankan dan membaca profil')
p('Siapkan dependensi, jalankan aplikasi, pilih A02, lalu catat tiga indikator, kategori prediksi, suara Lulus, saran, dan hasil evaluasi. Buka tabel bukti untuk membuktikan setiap angka. Hasil acuan: 88, 79, 74; Lulus; tiga suara Lulus; saran UTS; tiga dari empat kasus uji cocok.')
h('Praktikum 2: menghitung prediksi manual')
p('Gunakan A01 dengan nilai 72, 57, 52. Hitung jarak ke seluruh baris Historis, urutkan berdasarkan jarak dan ID, lalu ambil tiga baris. Hasil acuan: H05 berjarak 6, H04 berjarak 9, H06 berjarak 21. Labelnya Belum lulus, Lulus, Belum lulus sehingga hasil mayoritas Belum lulus.')
h('Praktikum 3: membaca evaluasi')
p('Bandingkan prediksi dan aktual empat baris Uji. Jelaskan kesalahan U03 dan hitung proporsi kecocokan. Hasil acuan: satu kesalahan, tiga kecocokan, 75%. Jelaskan mengapa angka tersebut tidak berarti peluang A02 lulus sebesar 75%.')
h('Praktikum 4: pertanyaan dan trace')
p('Tanpa Ollama, kirim pertanyaan saran belajar dan lihat ringkasan lengkap. Jika layanan Ollama tersedia, aktifkan model dan ulangi; periksa intent pada respons_llm dan bagian jawaban. Unduh JSON, temukan sumber baris, hash workbook, status, dan bukti yang dirujuk tiap jawaban.')
h('Pertanyaan pemahaman dan jawaban ringkas')
table(['Pertanyaan','Jawaban acuan'],[['Mengapa tidak memakai NilaiAkhir Aktif?','Nilai akhir belum tersedia; prediksi memakai tiga indikator yang sudah diketahui.'],['Apakah Ollama menghitung prediksi?','Tidak; Python menghitung KNN, Ollama memilih intent.'],['Mengapa saran A01 dan A02 sama?','UTS menjadi indikator minimum pada keduanya.'],['Apa arti jarak nol?','Ketiga indikator sama; bukan jaminan hasil akhirnya sama.'],['Bagaimana jika dua indikator minimum sama?','Gunakan urutan Kehadiran, Tugas, UTS.']])
p('Penilaian dapat mencakup ketepatan instalasi, perhitungan jarak dan suara, penelusuran bukti, penjelasan evaluasi, serta kemampuan membedakan prediksi dari kepastian dan sebab akibat.')

page(chapters[14])
h('Peta kode untuk belajar mandiri')
lines=(ROOT/'analyst.py').read_text(encoding='utf-8').splitlines()
needles=['def fail','def parse_intent','def analyze','    def read','    def label','    def predict','    e =','    routes =','    trace =','    if a.model:','def main','    context =','    if submitted:','    st.download_button','if __name__']
table(['Bagian','Baris awal analyst.py'],[[s.strip(),next(i for i,l in enumerate(lines,1) if l.startswith(s))] for s in needles])
p('Nomor baris merujuk kode yang dibaca pada penyusunan modul; dapat bergeser jika berkas diedit. Gunakan nama fungsi atau potongan kode untuk menemukan kembali bagian tersebut.')
h('Glosarium')
table(['Istilah','Arti dalam aplikasi'],[['Fitur','Indikator input: Kehadiran, Tugas, UTS.'],['Label','Kategori dari NilaiAkhir: Lulus atau Belum lulus.'],['KNN','Klasifikasi berdasarkan kelas data terdekat.'],['Manhattan','Jumlah selisih absolut antarfitur.'],['Intent','Kategori maksud pertanyaan.'],['Trace','Rekaman hasil, aturan, sumber, dan bukti.'],['SHA-256','Hash isi workbook untuk membedakan versi berkas.']])
h('Sumber lokal dan penutup pembelajaran')
p('analyst.py: seluruh aturan analisis, antarmuka, dan integrasi. Perkuliahan.xlsx: seluruh tabel contoh dan hasil hitung. readme perkuliahananalyst.txt: perintah peluncuran. trace-20261203-221551-778190.json, trace-20261203-221755-345191.json, trace-20261203-221757-541650.json, dan trace-20261203-221847-651347.json: contoh arsip format trace sebelum penggantian istilah pesan.')
p('Pemahaman utama yang perlu dikuasai adalah menelusuri hasil dari profil ke jarak, dari jarak ke tiga data historis, dari label historis ke suara, serta dari suara ke kategori prediksi. Setiap penggunaan hasil perlu tetap mempertimbangkan mutu data dan konteks pembelajaran.')
out=ROOT/'Modul_Analyst_Perkuliahan.docx';doc.save(out)
print(out)
print(json.dumps([{'id':r['id'],'prediksi':r['bukti']['prediksi']['teks'],'evaluasi':r['bukti']['evaluasi']['teks']} for r in results],ensure_ascii=False))

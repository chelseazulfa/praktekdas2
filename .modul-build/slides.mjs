import fs from 'node:fs/promises';
import path from 'node:path';
import {pathToFileURL} from 'node:url';
const ROOT=process.cwd(), TMP=path.join(ROOT,'.modul-build/slides');
const R='C:/Users/ASUS/.cache/codex-runtimes/codex-primary-runtime/dependencies';
process.env.RUNTIME_NODE_MODULES=R+'/node/node_modules';
const S='C:/Users/ASUS/.codex/plugins/cache/openai-primary-runtime/presentations/26.1205.12249/skills/presentations';
const {Presentation,PresentationFile}=await import(pathToFileURL(R+'/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs').href);
const U=await import(pathToFileURL(S+'/container_tools/artifact_tool_utils.mjs').href);
const L=await import(pathToFileURL(S+'/container_tools/native_layout_slots.mjs').href);
await fs.mkdir(TMP,{recursive:true});await fs.mkdir(path.join(ROOT,'presentasi'),{recursive:true});
const p=Presentation.create({slideSize:{width:1280,height:720}});
const F=U.resolvePresentationFont(), navy='#142D4E', teal='#087F8C', gray='#516277', bg='#F7F9FC';
const master=p.masters.add('Body master');
const layout=p.layouts.add('Isi');layout.setParentLayoutId(master.id);
const titleSlot=L.defineLayoutSlot(layout,{name:'Title',type:'title',index:0,position:{left:64,top:44,width:1152,height:66},style:{fontSize:'32pt',typeface:F,bold:true,color:navy,insets:0}});
L.addSlideNumber(master,{position:{left:1160,top:672,width:56,height:26},style:{fontSize:'10pt',typeface:F,color:gray,alignment:'right',insets:0}});
function text(s,str,x,y,w,h,size=20,color=navy,bold=false,name='Body'){
const z=s.shapes.add({name,geometry:'textbox',position:{left:x,top:y,width:w,height:h},fill:'none',line:{style:'solid',fill:'none',width:0}});z.text=str;z.text.style={typeface:F,fontSize:size+'pt',color,bold,insets:0,verticalAlignment:'top',autoFit:'none'};return z;}
function rect(s,x,y,w,h,fill){return s.shapes.add({geometry:'rect',position:{left:x,top:y,width:w,height:h},fill,line:{style:'solid',fill:'none',width:0}});}
function notes(s,cue,source='analyst.py, fungsi analyze dan main; Modul_Analyst_Perkuliahan.docx'){
s.speakerNotes.text=U.makeSpeakerNotesParagraphs({cues:[cue],sources:[source]});}
function slide(title,sub,cue,src){const s=p.slides.add({layoutId:layout.id});s.background.fill=bg;L.fillLayoutSlot(s,titleSlot,title);if(sub)text(s,sub,64,122,1140,56,18,gray,false,'Subtitle');notes(s,cue,src);return s;}
function pair(s,leftTitle,left,rightTitle,right){
text(s,leftTitle,64,215,530,44,23,teal,true,'Panel heading');text(s,left,64,278,530,320,22);
text(s,rightTitle,680,215,530,44,23,teal,true,'Panel heading');text(s,right,680,278,530,320,22);}
const tables=[];
function table(s,values,widths,y=210,h=340,x=64){const t=s.tables.add({rows:values.length,columns:values[0].length,left:x,top:y,width:widths.reduce((a,b)=>a+b,0),height:h,columnWidths:widths,values});
for(let i=0;i<values.length;i++)for(let j=0;j<values[i].length;j++){const c=t.getCell(i,j);c.fill=i===0?navy:(i%2?'#FFFFFF':'#EAF0F6');c.text.style={fontSize:'18pt',typeface:F,color:i===0?'#FFFFFF':navy,bold:i===0,insets:10,alignment:j>0&&typeof values[i][j]==='number'?'right':'left'};}
t.borders.assign({style:'solid',fill:'#D8E1EB',width:1});tables.push(p.slides.items.length);return t;}

let s=p.slides.add();s.background.fill=navy;
text(s,'APLIKASI ANALISIS PERKULIAHAN',72,92,1100,42,18,'#8DD9DC');
text(s,'Analyst\nPerkuliahan',72,195,1100,190,54,'#FFFFFF',true,'Title');
text(s,'Pembuatan aplikasi, cara kerja, dan interpretasi hasil',76,430,1040,80,25,'#D5E1ED',false,'Subtitle');
text(s,'6 Desember 2026',76,602,600,40,17,'#D5E1ED').text.italic=true;
notes(s,'Buka dengan pertanyaan: bagaimana tiga indikator perkuliahan menghasilkan prediksi yang dapat ditelusuri? Jelaskan bahwa presentasi memakai kode dan workbook proyek, bukan studi populasi mahasiswa.');

s=slide('Alur pembahasan','Dari persiapan aplikasi hingga pembacaan bukti hasil','Gunakan empat bagian ini untuk memberi arah presentasi. Bagian perhitungan dapat diperagakan bersama workbook.');
['01  Rancangan dan pembuatan','02  Data dan algoritma KNN','03  Hasil, saran, dan evaluasi','04  Penggunaan dan pengembangan'].forEach((t,i)=>text(s,t,85,220+i*91,1090,60,27,i===1?teal:navy,true));

s=slide('Informasi yang dihasilkan aplikasi','Tiga indikator menjadi masukan untuk analisis mahasiswa aktif','Ajak peserta membedakan perkiraan kategori, usulan diskusi, dan evaluasi. Ketiganya menjawab pertanyaan yang berbeda.');
pair(s,'Masukan mahasiswa','Kehadiran\n\nTugas\n\nUTS','Informasi keluaran','Prediksi kategori kelulusan\n\nUsulan diskusi belajar\n\nData pembanding dan hasil uji\n\nRekaman analisis dalam JSON');

s=slide('Komponen aplikasi','Python menghitung hasil dan Streamlit menyajikan antarmuka','Jelaskan pemisahan peran. Ollama bersifat opsional sehingga aplikasi tetap berguna tanpa model bahasa.');
table(s,[['Komponen','Peran'],['analyst.py','Logika analisis dan antarmuka'],['Perkuliahan.xlsx','Data Historis, Uji, dan Aktif'],['Streamlit','Pilihan ID, metrik, tabel, form, unduhan'],['openpyxl','Pembacaan data Excel'],['Ollama, opsional','Pemilihan jenis jawaban dari pertanyaan']],[350,802],205,390);

s=slide('Tahap pembuatan aplikasi','Urutan implementasi berdasarkan struktur kode saat ini','Ini merupakan rekonstruksi langkah implementasi, bukan riwayat pengembangan asli. Bahas mengapa validasi perlu selesai sebelum hasil ditampilkan.');
['1. Tentukan masukan, keluaran, dan batas analisis','2. Susun workbook dan validasi data','3. Implementasikan label, jarak, dan suara KNN','4. Tambahkan evaluasi, saran, serta trace JSON','5. Hubungkan intent Ollama dan antarmuka Streamlit'].forEach((t,i)=>text(s,t,74,210+i*77,1130,58,23));

s=slide('Menyiapkan dan menjalankan aplikasi','Letakkan analyst.py dan Perkuliahan.xlsx dalam folder yang sama','Perintah ini adalah petunjuk pemasangan untuk pengguna. Dependensi perlu dipasang pada interpreter yang sama dengan peluncur aplikasi.','readme perkuliahananalyst.txt; analyst.py, blok __main__');
text(s,'Pemasangan dependensi',64,218,1100,40,23,teal,true,'Panel heading');
rect(s,64,278,1152,70,'#E7EEF5');text(s,'python -m pip install streamlit openpyxl',88,296,1090,45,22);
text(s,'Peluncuran aplikasi',64,390,1100,40,23,teal,true,'Panel heading');rect(s,64,450,1152,70,'#E7EEF5');text(s,'python analyst.py',88,468,1090,45,25);
text(s,'Buka alamat Streamlit dari terminal. Hentikan server dengan Ctrl+C.',64,565,1140,60,20,gray);

s=slide('Workbook memisahkan tiga peran data','Header dan nama sheet harus sesuai dengan kode','Historis menghasilkan pembanding. Uji dipakai untuk pemeriksaan terhadap aktual. Aktif berisi mahasiswa sasaran.','Perkuliahan.xlsx, Historis!A1:E9, Uji!A1:E5, Aktif!A1:D3');
table(s,[['Sheet','Baris data','Kolom dan fungsi'],['Historis',8,'ID, Kehadiran, Tugas, UTS, NilaiAkhir'],['Uji',4,'Kolom sama, untuk memeriksa prediksi'],['Aktif',2,'ID, Kehadiran, Tugas, UTS']],[220,180,752],215,275);
text(s,'NilaiAkhir tersedia pada Historis dan Uji untuk menentukan label aktual.',64,540,1140,66,22,teal);

s=slide('Validasi dilakukan sebelum perhitungan','Gunakan nilai numerik 0–100 dan ID yang konsisten','Baris sepenuhnya kosong dilewati. openpyxl membaca nilai formula yang tersimpan, sehingga formula tanpa hasil tersimpan dapat gagal validasi.','analyst.py, analyze.read dan pemeriksaan train, test, active');
pair(s,'Syarat data','Minimal 3 baris Historis\n\nMinimal 1 baris Uji\n\nAktif berisi mahasiswa\n\nID terisi dan unik antarsheet','Pemeriksaan masukan','Kehadiran, Tugas, UTS: 0–100\n\nNilaiAkhir Historis/Uji: 0–100\n\nID sasaran terdapat pada Aktif\n\nHeader mengikuti skema kode');

s=slide('Alur fungsi utama','analyze menghitung bukti, main mengatur tampilan','Tunjukkan bahwa pemanggilan analyze membaca ulang workbook dan membentuk hasil terstruktur. main menerima hasil tersebut untuk menampilkan antarmuka.');
table(s,[['Fungsi','Tanggung jawab'],['fail','Menghasilkan ValueError dengan pesan'],['parse_intent','Memeriksa JSON dan kategori respons model'],['analyze','Validasi, prediksi, evaluasi, saran, dan trace'],['main','Sidebar, metrik, tabel, form, dan unduhan'],['Blok __main__','Meluncurkan Streamlit dari Python biasa']],[300,852],210,385);

s=slide('Alur pengolahan data','Satu pemanggilan analyze menyusun seluruh bukti lokal','Ikuti alur dari workbook ke hasil. Jalur pertanyaan opsional memilih bagian jawaban setelah seluruh bukti lokal tersedia.','analyst.py, analyze');
['Workbook\nExcel','Pembacaan\ndan validasi','KNN, saran,\ndan evaluasi','Trace JSON\ndan tampilan'].forEach((label,i)=>{const x=64+i*298;rect(s,x,285,258,140,i===3?teal:navy);text(s,label,x+18,322,222,90,22,'#FFFFFF',true);if(i<3)rect(s,x+258,352,40,4,teal);});
text(s,'Pertanyaan dengan Ollama memilih bagian jawaban dari bukti yang telah dihitung.',64,510,1140,100,24,teal);

s=slide('KNN mengambil tiga data historis terdekat','Label Lulus memakai ambang NilaiAkhir ≥60','KNN di sini tidak menjalankan pelatihan parameter. Setiap target dibandingkan langsung dengan seluruh Historis. Semua fitur dan suara berbobot sama.','analyst.py, label dan predict');
['1. Hitung selisih Kehadiran, Tugas, dan UTS','2. Jumlahkan selisih absolut menjadi jarak Manhattan','3. Urutkan jarak terkecil, lalu ID jika jaraknya sama','4. Ambil 3 data historis dan hitung suara Lulus','5. Minimal 2 suara Lulus menghasilkan prediksi Lulus'].forEach((t,i)=>text(s,t,74,210+i*77,1130,58,23));

s=slide('Contoh jarak Manhattan untuk A02','Profil A02: Kehadiran 88, Tugas 79, UTS 74','Gunakan H02 untuk mengajak peserta menghitung bersama. NilaiAkhir menentukan label H02, tetapi tidak ikut dijumlahkan ke jarak.','Perkuliahan.xlsx, Aktif!A3:D3 dan Historis!A3:E3; analyst.py, predict');
table(s,[['Indikator','A02','H02','Selisih absolut'],['Kehadiran',88,85,3],['Tugas',79,75,4],['UTS',74,70,4]],[350,220,220,362],210,280);
text(s,'Jarak H02 = 3 + 4 + 4 = 11',70,545,1110,65,31,teal,true);

s=slide('A02 memperoleh tiga suara Lulus','Tiga data terdekat mempunyai NilaiAkhir minimal 60','Terangkan bahwa tiga dari tiga adalah jumlah suara pembanding. Angka itu tidak mengukur probabilitas kelulusan individu.','Perkuliahan.xlsx, Historis!A2:E4 dan Aktif!A3:D3; hasil analyze("A02")');
table(s,[['ID historis','Jarak','NilaiAkhir','Label'],['H02',11,74,'Lulus'],['H01',14,82,'Lulus'],['H03',26,68,'Lulus']],[280,220,260,392],215,280);
text(s,'“Prediksi Lulus. 3 dari 3 data historis lulus.”',64,545,1140,70,27,teal,true);

s=slide('A01 memperoleh satu suara Lulus','Profil A01: Kehadiran 72, Tugas 57, UTS 52','Minta peserta membandingkan pola A01 dengan A02. Mayoritas dua data pembanding A01 mempunyai label Belum lulus.','Perkuliahan.xlsx, Historis!A5:E7 dan Aktif!A2:D2; hasil analyze("A01")');
table(s,[['ID historis','Jarak','NilaiAkhir','Label'],['H05',6,56,'Belum lulus'],['H04',9,62,'Lulus'],['H06',21,52,'Belum lulus']],[280,220,260,392],215,280);
text(s,'“Prediksi Belum lulus. 1 dari 3 data historis lulus.”',64,545,1140,70,25,teal,true);

s=slide('Saran mengikuti indikator paling rendah','A01 dan A02 sama-sama menerima saran pembahasan UTS','Saran bersumber dari dictionary actions. Model bahasa tidak menyusun saran baru. Jika nilai minimum sama, urutannya Kehadiran, Tugas, lalu UTS.','analyst.py, low, actions, bukti.dukungan; Perkuliahan.xlsx, Aktif!A2:D3');
table(s,[['Indikator minimum','Usulan diskusi'],['Kehadiran','Diskusikan hambatan mengikuti perkuliahan'],['Tugas','Tinjau satu tugas dan rubriknya bersama dosen'],['UTS','Bahas kembali soal UTS yang belum dikuasai']],[340,812],215,285);
text(s,'Saran menjadi pembuka percakapan pendampingan belajar.',64,550,1140,65,24,teal);

s=slide('Tiga dari empat kasus uji cocok','Kecocokan 75% pada empat baris Uji dalam workbook contoh','U03 merupakan satu kesalahan: model memprediksi Lulus, aktualnya Belum lulus. 75% dihitung dari 3/4 oleh materi presentasi, sedangkan UI menyajikan jumlah kecocokan.','Perkuliahan.xlsx, Uji!A2:E5; hasil analyze, bukti.evaluasi');
table(s,[['ID','Prediksi','Aktual','Cocok'],['U01','Lulus','Lulus','Ya'],['U02','Belum lulus','Belum lulus','Ya'],['U03','Lulus','Belum lulus','Tidak'],['U04','Lulus','Lulus','Ya']],[150,350,350,302],205,330);
text(s,'Sampel empat kasus belum cukup untuk menyimpulkan kinerja secara luas.',64,574,1140,62,20,gray);

s=slide('Ollama memilih bagian jawaban','Python tetap menghitung seluruh bukti analisis','Prompt berisi pertanyaan dan instruksi intent. Kode tidak mengirim tabel nilai dalam prompt. Tanpa Ollama, pertanyaan apa pun memperoleh ringkasan lokal lengkap.','analyst.py, routes, prompt, payload, parse_intent');
table(s,[['Intent','Bagian jawaban'],['prediksi','Profil dan prediksi'],['dukungan','Profil dan usulan diskusi'],['evaluasi','Hasil evaluasi data Uji'],['sebab','Batas data dan kepastian hasil'],['lain','Pemberitahuan di luar cakupan']],[340,812],205,390);

s=slide('Langkah penggunaan antarmuka','Alur demonstrasi untuk mahasiswa A02','Peragakan melalui aplikasi bila server tersedia. Presentasi menjelaskan komponen UI dari kode, tanpa mengklaim tangkapan layar aplikasi.','analyst.py, main');
['1. Pilih ID A02 pada sidebar','2. Baca tiga metrik dan hasil prediksi','3. Buka “Dasar prediksi dan evaluasi”','4. Kirim pertanyaan, dengan Ollama bila diperlukan','5. Unduh hasil analisis dalam format JSON'].forEach((t,i)=>text(s,t,74,210+i*77,1130,58,24));

s=slide('Trace JSON menyimpan hasil dan bukti','Setiap bagian jawaban merujuk kunci bukti asalnya','Jelaskan sumber seperti Historis!A3:E3 dan hash SHA-256. Hash membantu membedakan isi workbook, tetapi tidak mengenkripsi data. Kunci internal tetangga tetap digunakan pada JSON.','analyst.py, trace dan trace["jawaban"]');
pair(s,'Identitas analisis','ID mahasiswa dan nama berkas\n\nPertanyaan dan model\n\nHash SHA-256 workbook\n\nAturan dan status pemrosesan','Bukti yang tersedia','Profil mahasiswa\n\nTiga data historis dan jarak\n\nSaran serta hasil evaluasi\n\nJawaban dengan rujukan bukti');

s=slide('Pemeriksaan dan masalah umum','Periksa lingkungan, skema data, serta layanan model','Lakukan percobaan data salah pada salinan proyek. Analisis awal menangani beberapa error, tetapi jalur submit belum memiliki pembungkus error data yang sama.','analyst.py, validasi, penanganan error main dan permintaan Ollama');
table(s,[['Gejala','Pemeriksaan'],['Paket tidak ditemukan','Interpreter dan instalasi streamlit/openpyxl'],['Workbook gagal dibaca','Nama berkas, lokasi, sheet, dan header'],['Validasi nilai gagal','Angka 0–100 dan hasil tersimpan formula'],['Ollama gagal','Layanan localhost:11434 dan nama model'],['Jawaban tidak sesuai','Pertanyaan, respons_llm, dan intent model']],[390,762],205,390);

s=slide('Batas penggunaan hasil prediksi','Delapan baris Historis dan empat baris Uji mendukung demonstrasi','Hindari menjadikan kategori aplikasi sebagai keputusan kelulusan resmi. Aturan 60 dan k=3 berasal dari implementasi dan perlu disesuaikan dengan tujuan penggunaan.','Perkuliahan.xlsx, jumlah baris; analyst.py, bukti.batas dan predict');
pair(s,'Interpretasi hasil','Prediksi menunjukkan pola kemiripan\n\nJumlah suara bukan peluang pasti\n\nTiga fitur belum menjelaskan sebab pribadi','Pengembangan berikutnya','Perbaiki pemeriksaan skema data\n\nTambah data uji yang representatif\n\nCatat versi kode dan waktu analisis\n\nEvaluasi kebutuhan akses pengguna');

s=slide('Latihan menelusuri hasil A01','Gunakan profil 72, 57, dan 52 untuk memeriksa alur KNN','Berikan waktu peserta menghitung. Jawaban acuan: H05=6, H04=9, H06=21. Dua label Belum lulus menghasilkan kategori Belum lulus, dan UTS minimum menghasilkan saran UTS.','Perkuliahan.xlsx, Aktif!A2:D2, Historis!A2:E9; analyst.py, predict dan actions');
text(s,'Hitung jarak ke seluruh data Historis.',72,220,1120,60,28);
text(s,'Pilih tiga data terdekat dan tentukan suara mayoritas.',72,326,1120,80,28);
text(s,'Jelaskan prediksi dan alasan saran belajar yang muncul.',72,452,1120,80,28,teal,true);

s=slide('Diskusi','Bagaimana hasil analisis membantu pendampingan belajar?','Tutup dengan mengajak peserta menunjukkan bukti sebelum menyimpulkan. Bahas informasi tambahan apa yang diperlukan agar pendampingan sesuai kebutuhan mahasiswa.');
text(s,'Data apa yang masih perlu dikumpulkan?',72,230,1100,90,32,navy,true);
text(s,'Bagaimana memeriksa prediksi yang keliru?',72,365,1100,90,32,teal,true);
text(s,'Bagaimana menilai manfaat saran bagi mahasiswa?',72,500,1100,90,30,navy,true);

for(let i=0;i<p.slides.items.length;i++){
const png=await p.export({slide:p.slides.items[i],format:'png',scale:1});await fs.writeFile(path.join(TMP,`slide-${i+1}.png`),new Uint8Array(await png.arrayBuffer()));
}
const candidate=path.join(TMP,'candidate.pptx');await(await PresentationFile.exportPptx(p)).save(candidate);
await U.finalizePresentation({workspaceDir:ROOT,candidatePath:candidate,finalPath:path.join(ROOT,'presentasi/Presentasi_Analyst_Perkuliahan.pptx'),pythonExecutable:R+'/python/python.exe',integrityValidatorPath:S+'/container_tools/inspect_presentation_package_integrity.py',layoutValidatorPath:S+'/container_tools/inspect_presentation_layout_geometry.py',layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-bullet-geometry',...tables.flatMap(n=>['--require-native-table-slide',String(n)])],requiredNativeTableOwnerSlides:tables,fontPolicy:{basis:'design',families:[F]},verifyArtifactToolImport:true,receiptPath:path.join(TMP,'validation.json')});
console.log('Created',p.slides.items.length,'slides',F);

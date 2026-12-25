"""Data Taqwim 2027 PSD. Pinda di sini, kemudian jalankan: python3 src/build.py"""
from datetime import date
Y = 2027
def d(day, m): return date(Y, m, day)
BULAN = ["Januari","Februari","Mac","April","Mei","Jun","Julai","Ogos","September","Oktober","November","Disember"]
BLN3 = ["Jan","Feb","Mac","Apr","Mei","Jun","Jul","Ogos","Sep","Okt","Nov","Dis"]
HARI = ["Isnin","Selasa","Rabu","Khamis","Jumaat","Sabtu","Ahad"]
HARI3 = ["Isn","Sel","Rab","Kha","Jum","Sab","Ahd"]

# Awal bulan Hijrah (takwim Malaysia)
HIJRI = [
 ("Rejab 1448H", date(2026,12,11)), ("Syaaban 1448H", d(10,1)), ("Ramadan 1448H", d(8,2)), ("Syawal 1448H", d(10,3)),
 ("Zulkaedah 1448H", d(9,4)), ("Zulhijah 1448H", d(8,5)), ("Muharam 1449H", d(6,6)), ("Safar 1449H", d(6,7)),
 ("Rabiulawal 1449H", d(4,8)), ("Rabiulakhir 1449H", d(2,9)), ("Jamadilawal 1449H", d(2,10)), ("Jamadilakhir 1449H", d(31,10)),
 ("Rejab 1449H", d(30,11)), ("Syaaban 1449H", d(29,12))]

# (tarikh, nama, nama ringkas, peringkat, catatan)
P, N = "Persekutuan", "Negeri Johor"
CUTI = [
 (d(22,1),"Hari Thaipusam","Thaipusam",N,""),
 (d(6,2),"Tahun Baharu Cina","Tahun Baharu Cina",P,"Sabtu: tiada cuti ganti"),
 (d(7,2),"Tahun Baharu Cina (Hari Kedua)","Tahun Baharu Cina",P,"Ahad: lihat cuti ganti"),
 (d(8,2),"Awal Ramadan","Awal Ramadan",N,"Tertakluk pengisytiharan"),
 (d(10,3),"Hari Raya Aidilfitri","Hari Raya Aidilfitri",P,"Tertakluk pengisytiharan"),
 (d(11,3),"Hari Raya Aidilfitri (Hari Kedua)","Hari Raya Aidilfitri",P,"Tertakluk pengisytiharan"),
 (d(23,3),"Hari Keputeraan Sultan Johor","Keputeraan Sultan Johor",N,""),
 (d(1,5),"Hari Pekerja","Hari Pekerja",P,"Sabtu: tiada cuti ganti"),
 (d(17,5),"Hari Raya Aidiladha","Hari Raya Aidiladha",P,"Tertakluk pengisytiharan"),
 (d(20,5),"Hari Wesak","Hari Wesak",P,""),
 (d(6,6),"Awal Muharam (Maal Hijrah) 1449H","Awal Muharam",P,"Ahad: lihat cuti ganti"),
 (d(7,6),"Hari Keputeraan Yang di-Pertuan Agong","Hari Keputeraan YDP Agong",P,""),
 (d(11,7),"Hari Hol Almarhum Sultan Iskandar","Hari Hol Alm. Sultan Iskandar",N,"Ahad: lihat cuti ganti"),
 (d(15,8),"Maulidur Rasul","Maulidur Rasul",P,"Ahad: lihat cuti ganti"),
 (d(31,8),"Hari Kebangsaan","Hari Kebangsaan",P,""),
 (d(16,9),"Hari Malaysia","Hari Malaysia",P,""),
 (d(28,10),"Hari Deepavali","Deepavali",P,"Tertakluk pindaan"),
 (d(25,12),"Hari Krismas","Krismas",P,"Sabtu: tiada cuti ganti")]
GANTI = [(d(9,2),"Tahun Baharu Cina (Hari Kedua)"),(d(8,6),"Awal Muharam"),(d(12,7),"Hari Hol Almarhum Sultan Iskandar"),(d(16,8),"Maulidur Rasul")]
ISLAM = [(d(6,1),"Israk dan Mikraj (27 Rejab 1448H)"),(d(24,2),"Nuzul al-Quran (17 Ramadan 1448H)"),(d(26,12),"Israk dan Mikraj (27 Rejab 1449H)")]

# (tarikh, nama penuh, nama ringkas, kategori cadangan, tarikh simpanan)
KURSUS = [
 (d(16,1),"Asas Urutan Tradisional Jawa","Asas Urutan Tradisional Jawa","Kursus pendek",d(20,3)),
 (d(20,2),"Personal Branding & Marketing Terapis","Personal Branding Terapis","Keusahawanan",d(10,4)),
 (d(27,3),"Asas Refleksologi Kaki","Asas Refleksologi Kaki","Kursus pendek",d(3,4)),
 (d(17,4),"Urutan Kepala, Bahu & Tengkuk","Urutan Kepala, Bahu & Tengkuk","Kursus pendek",d(24,4)),
 (d(29,5),"Pengenalan Sports Massage","Pengenalan Sports Massage","Pembangunan profesional",d(12,6)),
 (d(19,6),"Face Bojin Massage","Face Bojin Massage","Peningkatan kemahiran",d(26,6)),
 (d(17,7),"Teknik Urutan Tangan & Kaki","Teknik Urutan Tangan & Kaki","Kursus pendek",d(24,7)),
 (d(21,8),"Asas Lymphatic Drainage Massage","Asas Lymphatic Drainage","Pembangunan profesional",d(28,8)),
 (d(25,9),"Pembuatan Sabun Tradisional","Pembuatan Sabun Tradisional","Bengkel kemahiran",d(2,10)),
 (d(16,10),"Asas Bekam Kering","Asas Bekam Kering","Kursus pendek",d(23,10)),
 (d(20,11),"Urutan Signature Bro Zil","Urutan Signature Bro Zil","Masterclass",d(27,11)),
 (d(11,12),"Grandmaster Skill Signature Pak Su Den","Grandmaster Skill Pak Su Den","Masterclass",d(4,12))]

# Kelas yang telah DISAHKAN: (kod, senarai tarikh, nama penuh, nama ringkas, kod warna)
SAH = [
 ("D01",[d(9,1)],"Kelas Bone Therapy","Bone Therapy","K"),
 ("D02",[d(23,1),d(24,1)],"Kelas Urutan Saraf Wanita Secara Tradisional Pak Su Den","Urutan Saraf Wanita","W"),
 ("D03",[d(23,1),d(24,1)],"Kelas Urutan Seluruh Badan Secara Tradisional Pak Su Den","Urutan Seluruh Badan","K"),
 ("D04",[d(30,1)],"Kursus Asas Bekam","Asas Bekam","K")]

GGMC = [d(1,5), d(2,5)]

# Aktiviti bulanan: M = hari pengurusan, L = hari terapis, P = pemeriksaan premis dan stok
M = [d(x,i+1) for i,x in enumerate([5,2,2,6,11,1,6,3,7,5,2,7])]
L = [d(x,i+1) for i,x in enumerate([13,17,17,14,26,16,14,11,15,13,10,15])]
PR = [d(x,i+1) for i,x in enumerate([25,22,29,26,31,28,26,30,27,25,29,27])]
NILAI = [d(24,3),d(23,6),d(22,9),d(22,12)]
AUDIT = [d(25,3),d(24,6),d(23,9),d(23,12)]
CSR = [d(11,4),d(10,10)]
TEAM, BUKA, RAYA, HARGA, P2028 = d(25,7), d(26,2), d(21,3), d(18,12), d(14,12)
# (aktiviti, kekerapan, masa, tarikh, kod warna)
OPS = [
 ("Mesyuarat Pengurusan","Setiap bulan","10.00–11.30 pagi",M,"M"),
 ("Mesyuarat Terapis","Setiap bulan","9.00–10.00 pagi",L,"L"),
 ("Latihan Dalaman Terapis","Setiap bulan","10.00 pagi–12.00 tgh hari",L,"L"),
 ("Pemeriksaan Kebersihan Premis","Setiap bulan","9.00–10.00 pagi",PR,"P"),
 ("Pemeriksaan Stok Produk","Setiap bulan","10.00–11.00 pagi",PR,"P"),
 ("Penilaian Prestasi Terapis","Setiap 3 bulan","9.00 pagi–12.00 tgh hari",NILAI,"M"),
 ("Semakan Kewangan","Setiap bulan","9.00–10.00 pagi",M,"M"),
 ("Audit Dalaman","Setiap 3 bulan","9.00 pagi–12.00 tgh hari",AUDIT,"M"),
 ("Perancangan Pemasaran","Setiap bulan","11.30 pagi–12.30 tgh hari",M,"M"),
 ("Program CSR","Setiap 6 bulan","9.00 pagi–1.00 tgh hari",CSR,"M"),
 ("Team Building","Setahun sekali","9.00 pagi–5.00 petang",[TEAM],"M"),
 ("Majlis Berbuka Puasa","Ramadan","Mulai 6.30 petang",[BUKA],"G"),
 ("Jamuan Hari Raya","Syawal","11.00 pagi–3.00 petang",[RAYA],"G"),
 ("Majlis Penghargaan Terapis","Disember","8.00–10.00 malam",[HARGA],"G"),
 ("Mesyuarat Perancangan 2028","Disember","9.00 pagi–12.00 tgh hari",[P2028],"M")]

WARNA = [ # kod, hex, kategori, warna teks
 ("K","55BCEB","Kursus Academy Pak Su Den","202020"),("M","17365D","Program rasmi pengurusan","FFFFFF"),
 ("B","FFD966","Kursus kolaborasi","202020"),("L","92D050","Latihan dalaman","202020"),
 ("A","C9A0DC","Program antarabangsa","202020"),("C","E06666","Cuti umum","202020"),
 ("","FCE4D6","Sabtu dan Ahad","202020"),("W","F4B6C2","Program khas wanita","202020"),
 ("P","D9D9D9","Penyelenggaraan premis","202020"),("G","D4AF37","Majlis rasmi dan penghargaan","202020")]

# Bank kursus: (nama, tempoh dicadangkan, prasyarat / penilaian)
S1="1 hari"; S2="2–3 hari"; PJ="Berbilang hari"
BANK = [
("A. Urutan tradisional dan holistik",[
 ("Asas Urutan Tradisional Melayu",S1,"Tiada; peringkat pengenalan"),
 ("Asas Urutan Tradisional Jawa",S1,"Tiada; berkait dengan K01"),
 ("Urutan Separuh Badan",S1,"Digalakkan selepas kursus asas urutan"),
 ("Urutan Seluruh Badan","2 hari","Kelas disahkan pada 23–24 Januari (D03); kursus asas urutan digalakkan"),
 ("Urutan Aroma Terapi",S1,"Asas urutan; pengetahuan alahan dan kontraindikasi minyak"),
 ("Urutan Sengkak Tradisional",S2,"Terapis berpengalaman; saringan kontraindikasi; penilaian amali"),
 ("Urutan Selepas Bersalin",PJ,"Terapis berpengalaman; anatomi; saringan kesihatan; penilaian kompetensi"),
 ("Urutan Ibu Mengandung",PJ,"Terapis berpengalaman; latihan keselamatan khusus; penilaian kompetensi"),
 ("Teknik Urutan Signature Pak Su Den",S2,"Kursus asas urutan; penilaian amali")]),
("B. Urutan sukan dan kemahiran profesional",[
 ("Sports Massage Level 1",S2,"Asas urutan dan anatomi; penilaian amali"),
 ("Sports Massage Level 2",PJ,"Lulus Sports Massage Level 1; penilaian kompetensi"),
 ("Deep Tissue Massage",S2,"Asas urutan dan anatomi; penilaian amali"),
 ("Basic Stretching",S1,"Tiada; peringkat pengenalan"),
 ("Myofascial Release",PJ,"Anatomi dan pengalaman terapis; penilaian kompetensi"),
 ("Asas Anatomi dan Fisiologi",S2,"Tiada; penilaian teori"),
 ("Posture & Body Mechanics Therapist",S1,"Untuk terapis aktif"),
 ("Teknik Penjagaan Diri Terapis",S1,"Untuk terapis aktif")]),
("C. Terapi komplementari",[
 ("Asas Bekam",S1,"Kelas disahkan pada 30 Januari (D04); kawalan jangkitan; semak keperluan peraturan"),
 ("Bekam Api",S2,"Asas Bekam; latihan keselamatan api; penilaian amali"),
 ("Asas Refleksologi",S1,"Tiada; berkait dengan K03"),
 ("Foot Spa & Foot Treatment",S1,"Kebersihan peralatan dan saringan kulit"),
 ("Hot Stone Massage",S2,"Asas urutan; keselamatan suhu; penilaian amali"),
 ("Herbal Compress",S1,"Asas urutan; keselamatan suhu dan alahan herba"),
 ("Lymphatic Drainage Massage",PJ,"Anatomi; saringan kontraindikasi; penilaian kompetensi; lanjutan K08"),
 ("Face Bojin Massage",S1,"Tiada; berkait dengan K06")]),
("D. Pembangunan perniagaan",[
 ("Personal Branding Terapis",S1,"Tiada; berkait dengan K02"),
 ("Pengurusan Pusat Rawatan",S2,"Untuk pemilik atau penyelia pusat"),
 ("Pengurusan Kewangan Terapis",S1,"Tiada"),
 ("Sistem Tempahan Pelanggan",S1,"Tiada; peserta membawa peranti sendiri"),
 ("Customer Service Excellence",S1,"Tiada"),
 ("Digital Marketing untuk Terapis",S1,"Tiada; peserta membawa peranti sendiri"),
 ("Penghasilan Kandungan TikTok dan Facebook",S1,"Tiada; peserta membawa peranti sendiri"),
 ("Etika dan Profesionalisme Terapis",S1,"Tiada")]),
("E. Persediaan pertandingan",[
 ("Massage Championship Preparation",PJ,"Terapis berpengalaman; penilaian kesediaan"),
 ("Teknik Persembahan Pertandingan",S1,"Terapis berpengalaman"),
 ("Grooming & Professional Image",S1,"Tiada"),
 ("Competition Rules & Scoring",S1,"Rujuk peraturan rasmi penganjur"),
 ("International Massage Masterclass",S2,"Terapis berpengalaman; tenaga pengajar perlu disahkan"),
 ("World Champion Signature Skills",S2,"Terapis berpengalaman; penilaian amali")])]
ANTARA = ["International Massage Championship","World Massage Championship","International Judge Appointment","International Masterclass","Overseas Training","Program Tenaga Pengajar Jemputan","Program Kolaborasi Akademi","Program Bersama Persatuan","Pameran dan Demonstrasi Kemahiran","Program Malaysia Therapist Team"]

# Audit Metode, Notasi, dan Langkah Pengerjaan Dosen (Materi `W9`-`W13`)

Dokumen ini merupakan hasil audit langsung terhadap seluruh berkas slide kuliah berawalan `W` (minggu 9 sampai 13) pada folder `Materi/`, termasuk inspeksi visual halaman yang menyimpan rumus sebagai gambar (terutama `Slide W10` hal. 1-16 dan `Slide W9` hal. 9). Seluruh file lain di folder `Materi/` yang tidak termasuk seri `Slide W9`-`W13` diabaikan sesuai filter ketat.

## 1. Daftar File `Materi/` yang Diaudit
1. `Materi/Slide W9 Pengenalan Hipotesis bag 1 (1).pdf` (11 halaman; hal. 9 diinspeksi visual)
2. `Materi/Slide W10 Hipotesis Bag 2.pdf` (16 halaman; seluruh 16 halaman dirender PNG dan diinspeksi visual karena berformat gambar)
3. `Materi/Slide W11 Uji Chi Square.pdf` (22 halaman; teks & tabel perhitungan terekstrak utuh)
4. `Materi/Slide W12 ANOVA.pdf` (38 halaman; materi One-Way ANOVA pada hal. 1-27, Two-Way ANOVA pada hal. 28-38)
5. `Materi/Slide W13 Korelasi dan Regresi.pdf` (26 halaman; korelasi Pearson, uji t korelasi, regresi linear & partisi variansi)

---

## 2. Urutan dan Redaksi Tahapan Uji Hipotesis Versi Dosen
Pada `Slide W10` (hal. 5-16), `Slide W11` (hal. 5, 10-18), dan `Slide W12` (hal. 14, 18-26), dosen menggunakan **6 tahap bernomor konsisten** (didahului `Langkah 0: Diketahui & Ditanya` pada W11):

- **Langkah 0 (Opsional/Konteks Soal):** Tulis `Diketahui` dan `Ditanya` serta identifikasi jenis uji.
- **1.** `H₀ : ...` (perumusan hipotesis nol secara terpisah di nomor 1, misal `H₀ : μ₁ − μ₂ = 0` atau `H₀ : p = 0,50`, `H₀ : μ₁ = μ₂ = ... = μₖ`, `H₀ : variabel saling bebas`).
- **2.** `H₁ : ...` (perumusan hipotesis alternatif secara terpisah di nomor 2 yang menentukan arah uji: dua sisi `≠`, satu sisi kanan `>`, atau satu sisi kiri `<`).
- **3.** `α = 0,05` (taraf keberartian / taraf nyata, disertai derajat kebebasan `v` bila relevan).
- **4.** `Daerah kritis` (menuliskan batas kritis dari tabel distribusi beserta rumus statistik ujinya, contoh: `Daerah kritis t' < -t_(α/2; v) atau t' > t_(α/2; v)`, `Daerah kritis z > 1,645`, `Daerah kritis F_hitung > F(α; v₁; v₂)`, atau `Daerah kritis χ²_hitung > χ²_(α ; v)`).
- **5.** `Perhitungan` (menuliskan ringkasan komponen antara dan substitusi angka ke rumus statistik uji / tabel ANOVA / tabel Chi-Square).
- **6.** `Keputusan` dan `Kesimpulan`: membandingkan nilai statistik uji terhadap batas daerah kritis (`Tolak H₀` atau `Gagal menolak H₀` / `H₀ tidak ditolak`), diikuti kalimat kesimpulan kontekstual.

---

## 3. Aturan Pemilihan & Rumus Uji Beda 2 Rataan (`Slide W10` hal. 3-6, 14, 16)
Pada `Slide W10` hal. 4, pengujian 2 rataan independen (`H₀ : μ₁ − μ₂ = d₀`, dengan `d₀ = 0` untuk uji kesamaan rataan) dibagi menjadi tiga kasus:
- **Kasus (c):** `σ₁` dan `σ₂` diketahui -> memakai Uji Z:
  `z = [(x̄₁ − x̄₂) − d₀] / √(σ₁²/n₁ + σ₂²/n₂)`
  *(Catatan: syarat `n ≥ 30` hanya dicantumkan pada Uji 1 Rataan Kasus (a) hal. 3, sedangkan pada Uji 2 Rataan hal. 4 pemilihan kasus ditentukan oleh diketahui tidaknya `σ₁, σ₂` dan kesamaan variansi `σ₁ = σ₂` vs `σ₁ ≠ σ₂`.)*
- **Kasus (d):** `σ₁` dan `σ₂` tidak diketahui, tetapi `σ₁ = σ₂` (variansi homogen / *Pooled t-test*):
  `sₚ² = [(n₁ − 1)s₁² + (n₂ − 1)s₂²] / (n₁ + n₂ − 2)`
  `t = [(x̄₁ − x̄₂) − d₀] / [sₚ √(1/n₁ + 1/n₂)]`, dengan `v = n₁ + n₂ − 2`
- **Kasus (e):** `σ₁` dan `σ₂` tidak diketahui, dan `σ₁ ≠ σ₂` (variansi tidak sama / *Unpooled t'-test*):
  `t' = [(x̄₁ − x̄₂) − d₀] / √(s₁²/n₁ + s₂²/n₂)`
  `v = (s₁²/n₁ + s₂²/n₂)² / [ (s₁²/n₁)²/(n₁ − 1) + (s₂²/n₂)²/(n₂ − 1) ]`
  Daerah kritis dua arah: `t' < −t_(α/2; v)` atau `t' > t_(α/2; v)`.

### Uji Prasyarat Kesamaan Variansi (`Slide W10` hal. 14 & 16 - Uji Statistik F Rasio 2 Variansi)
Untuk menentukan Kasus (d) vs Kasus (e) secara formal, `Slide W10` hal. 14 dan 16 mengajarkan **Uji F Rasio 2 Variansi**:
- `1. H₀ : σ₁² = σ₂²`
- `2. H₁ : σ₁² ≠ σ₂²`
- `3. α = 0,05` (uji dua arah: `α/2 = 0,025`), `v₁ = n₁ − 1`, `v₂ = n₂ − 1`
- `4. Daerah kritis`: `f < f_(1−α/2)(v₁, v₂)` atau `f > f_(α/2)(v₁, v₂)`, dengan `f_(1−α/2)(v₁, v₂) = 1 / f_(α/2)(v₂, v₁)`
- `5. Statistik uji`: `f = s₁² / s₂²`
- **Hasil pada sampel penelitian (`n₁ = 31`, `s₁² = 1.342,8989`, `n₂ = 350`, `s₂² = 827,1481`):**
  `f = 1.342,8989 / 827,1481 = 1,6235` melampaui batas atas `f_(0,025)(30, 349) = 1,6085` (`p = 0,0456 < 0,05`), sehingga **Tolak H₀ (`σ₁² ≠ σ₂²`)**. Oleh karena itu, berdasarkan alur resmi `Slide W10`, Uji Hipotesis 1 wajib memakai **Kasus (e): Uji `t'` (Unpooled / Welch-Satterthwaite)** dengan notasi dosen `t'` dan `v`.
- **Selang Kepercayaan 95% untuk `(μ₁ − μ₂)` (Kasus e, rujukan Walpole):**
  `CI₉₅%(μ₁ − μ₂) = (x̄₁ − x̄₂) ± t_(α/2; v) × √(s₁²/n₁ + s₂²/n₂)`

---

## 4. Rumus Uji 1 Proporsi & Selang Kepercayaan 95% (`Slide W10` hal. 9-10)
- **Hipotesis (`Slide W10` hal. 10):**
  - `1. H₀ : p = p₀` (atau `p ≤ p₀` sesuai tabel arah uji `Slide W9` hal. 9; pada soal `W10` hal. 10 ditulis `H₀ : p = 0,6`, `H₁ : p > 0,6`)
  - `2. H₁ : p > p₀` (uji satu sisi kanan)
- **Statistik Uji (`Slide W10` hal. 9-10):**
  - `p̂ = x / n`, `q₀ = 1 − p₀`
  - `z = (p̂ − p₀) / √(p₀ q₀ / n)` (penyebut memakai `p₀ q₀`, bukan `p̂ q̂`)
- **Daerah Kritis (`α = 0,05`, satu sisi kanan):** `z > z_(0,05) = 1,645`
- **Selang Kepercayaan 95% untuk Proporsi `p` (rujukan Walpole, menggunakan `q̂ = 1 − p̂`):**
  - Dua arah: `p̂ ± z_(α/2) √(p̂ q̂ / n)` dengan `z_(0,025) = 1,96`
  - Catatan pelengkap batas bawah satu arah 95%: `p ≥ p̂ − z_(0,05) √(p̂ q̂ / n)`

---

## 5. Notasi & Rumus Manual One-Way ANOVA (`Slide W12` hal. 7-27)
Perbedaan notasi paling menonjol terdapat pada One-Way ANOVA (`Slide W12` hal. 8-15):
- **Notasi Resmi Dosen:**
  - `SST` = Sum of Squares Total
  - **`SSK`** dan **`MSK`** = Sum of Squares / Mean Square **Kolom (Perlakuan / antar-kelompok)**. *(Slide W12 hal. 8 & 10 secara eksplisit menegaskan bahwa `SSB` hanya dipakai untuk Blok pada Two-Way ANOVA, bukan untuk One-Way ANOVA!)*
  - **`SSE`** dan **`MSE = S²`** = Sum of Squares / Mean Square **Error (di dalam kelompok)** (bukan `SSW` / `MSW`).
  - Simbol derajat kebebasan: **`v`** (`v₁ = k − 1`, `v₂ = N − k` untuk ukuran sampel berbeda, total `N − 1`).
  - Simbol total data: `T•ⱼ` (jumlah data kelompok `j`), `T••` (jumlah seluruh data), `yᵢⱼ` (data ke-`i` di kelompok `j`), `nⱼ` (banyak data kelompok `j`), `N = ∑ nⱼ` (banyak seluruh sampel ANOVA = 381).
- **Rumus Jalan Pintas Ukuran Sampel Berbeda (`Slide W12` hal. 13, dipakai karena `classical` memiliki `nⱼ = 45` dan 7 genre lain `nⱼ = 48`):**
  - `SST = ∑ⱼ₌₁ᵏ ∑ᵢ₌₁ⁿʲ yᵢⱼ² − T••² / N`
  - `SSK = ∑ⱼ₌₁ᵏ (T•ⱼ² / nⱼ) − T••² / N`
  - `SSE = SST − SSK` (verifikasi: `SSK + SSE = SST`)
  - `MSK = SSK / (k − 1)`
  - `MSE = S² = SSE / (N − k)`
  - `F_hitung = MSK / MSE`
- **Format Tabel One-Way ANOVA Dosen (`Slide W12` hal. 15, 20, 23, 26):**
  Kolom: `Sumber Variansi | SS | v | MS | F_hitung` dengan baris: `Perlakuan`, `Error`, `Total`.
- **Notasi Nilai Kritis:** `F(α; v₁; v₂)` = `F(0,05; 7; 373)` -> Daerah kritis: `Tolak H₀ jika F_hitung > F_tabel`.
- **Uji Lanjut (`Slide W12` hal. 27):** Slide menyebut bahwa ANOVA hanya menjawab ada tidaknya perbedaan rata-rata dan memerlukan uji lanjut (misalnya uji Tukey) untuk mengetahui pasangan yang berbeda, namun uji lanjut tidak dibahas perhitungannya di kelas. Oleh karena itu, perhitungan manual (tulis tangan) selesai pada Tabel ANOVA + keputusan Uji F, sedangkan Post-Hoc Tukey HSD disajikan sebagai konfirmasi analitis tambahan via Python di laporan.

---

## 6. Notasi & Rumus Manual Uji Chi-Square Independensi (`Slide W11` hal. 3-18)
- **Notasi Resmi Dosen (`Slide W11` hal. 6-8):**
  - `o` (`oᵢⱼ`) = frekuensi observasi sel `(i, j)` (huruf kecil)
  - `e` (`eᵢⱼ`) = frekuensi harapan sel `(i, j)` (huruf kecil)
  - `r` = jumlah baris, `k` = jumlah kolom (bukan `c`)
  - `nᵢₒ` = total baris `i`, `nₒⱼ` = total kolom `j`, `n` = total observasi
  - Derajat kebebasan: **`v = (r − 1)(k − 1)`**
  - Nilai kritis: **`χ²_(α ; v)`** (mis. `χ²_(0,05 ; 2) = 5,991`)
- **Rumus:**
  - `eᵢⱼ = (nᵢₒ × nₒⱼ) / n`
  - `χ² = ∑ᵢ₌₁ʳ ∑ⱼ₌₁ᵏ (oᵢⱼ − eᵢⱼ)² / eᵢⱼ` (**tanpa koreksi Yates**, sesuai contoh Soal 1, 2, dan 3 pada `Slide W11` hal. 11, 15, 18 -> konsisten dengan `scipy.stats.chi2_contingency(..., correction=False)`).
- **Syarat & Penggabungan Sel (`Slide W11` hal. 14 & 20):**
  - Syarat wajib: **setiap sel `e ≥ 5`**.
  - Jika ada `e < 5`, syarat dilanggar -> gabungkan kategori baris yang berdekatan/serumpun -> hitung ulang `r`, `v = (r − 1)(k − 1)`, `χ²_(α ; v)`, serta hitung ulang `e` dan `χ²` pada tabel baru.
- **Format Tabel Perhitungan Manual (`Slide W11` hal. 11, 15, 18):**
  Kolom: `Sel | o | e | o − e | (o − e)² | (o − e)² / e` dengan baris bawah `Jumlah | χ² = ...`.

---

## 7. Notasi & Rumus Korelasi dan Regresi (`Slide W13` hal. 3-26)
- **Pedoman Interpretasi `|r|` Atribusi Walpole (`Slide W13` hal. 5):**
  - `0,00 - 0,199` : **Sangat rendah**
  - `0,20 - 0,399` : **Rendah**
  - `0,40 - 0,599` : **Cukup**
  - `0,60 - 0,799` : **Kuat**
  - `0,80 - 1,000` : **Sangat kuat**
  *(Catatan slide: tabel ini digunakan setelah uji korelasi menunjukkan hasil signifikan.)*
- **Rumus Manual Korelasi Pearson (`Slide W13` hal. 6, 11, 19):**
  - `Sₓₓ = ∑x² − (∑x)² / n`
  - `Sᵧᵧ = ∑y² − (∑y)² / n`
  - `Sₓᵧ = ∑xy − (∑x)(∑y) / n`
  - `r = Sₓᵧ / √(Sₓₓ · Sᵧᵧ)`
  - Koefisien determinasi: `r²` (dalam persen).
- **Uji Hipotesis Korelasi (`Slide W13` hal. 8 & 12):**
  - `1. H₀ : ρ = 0`, `2. H₁ : ρ ≠ 0`
  - `3. α = 0,05 ; v = n − 2 -> t_(α/2 ; n−2)`
  - `4. t = r √(n − 2) / √(1 − r²)`
  - Tolak `H₀` jika `|t_hitung| > t_(α/2 ; n−2)`.
- **Regresi Linear (`Slide W13` hal. 14-24, 26):**
  - Regresi sederhana: populasi `y = α + βx + ε`, sampel `ŷ = a + bx`, residual `e = y − ŷ`, partisi variansi `SST = SSR + SSE`, standar error estimasi `Sₑ = √(SSE / (n − 2))` (`MSE = Sₑ²`), uji parsial `t = (b − β₀) / S_b`.
  - Perluasan ke regresi linear berganda (`k` variabel bebas, disebut pada `W13` hal. 14): `ŷ = a + b₁x₁ + b₂x₂ + ... + bₖxₖ` (populasi `y = β₀ + β₁x₁ + ... + βₖxₖ + ε`), partisi `SST = SSR + SSE`, `R² = SSR / SST`, `Sₑ = √(SSE / (n − k − 1))`, uji simultan `F = MSR / MSE` (`v₁ = k`, `v₂ = n − k − 1`), dan uji parsial `t = bⱼ / S_(bⱼ)` (`v = n − k − 1`).

---

## 8. Kebiasaan Pembulatan & Penulisan Nilai Kritis Tabel Dosen
- **Nilai Kritis Tabel:**
  - `Z_tabel`: 2-3 desimal (`z_(0,025) = 1,96`, `z_(0,05) = 1,645`).
  - `t_tabel`: 3 desimal dengan notasi `t_(α/2 ; v)` atau `t_(α ; v)`.
  - `F_tabel`: 2-3 desimal dengan notasi `F(α; v₁; v₂)` (untuk dua arah pada uji rasio variansi: `F bawah = 1 / F(α/2; v₂; v₁)` dan `F atas = F(α/2; v₁; v₂)`).
  - `χ²_tabel`: 3 desimal dengan notasi `χ²_(α ; v)` (mis. `χ²_(0,05 ; 2) = 5,991`).
- **Pembulatan Hitungan:** Slide dosen menampilkan 2-3 desimal pada contoh soal sederhana (dan 4 desimal pada rasio kecil seperti `(o − e)² / e` di `W11` hal. 15). Dalam analisis dan panduan tulis tangan laporan ini, digunakan **4 desimal konsisten** pada komponen antara/statistik hitung agar identik dengan Python, serta **3 desimal** untuk nilai kritis tabel distribusi (`1,645`, `1,960`, `2,034`, `5,991`, `2,034`, `1,609`).

---

## 9. Ringkasan Penyesuaian Utama yang Diterapkan
| Bagian | Metode Sebelumnya | Penyesuaian Sesuai Materi Dosen (`W9`-`W13`) |
|---|---|---|
| **Urutan Uji Hipotesis** | 6 tahap (H0 & H1 digabung di tahap 1) | 6 tahap resmi dosen (`1. H₀`, `2. H₁`, `3. α`, `4. Daerah kritis & rumus`, `5. Perhitungan`, `6. Keputusan & Kesimpulan`) + `Diketahui/Ditanya`. |
| **Uji Hipotesis 1 (`popularity`)** | Langsung Welch t-test tanpa uji prasyarat variansi | Didahului **Uji F Rasio 2 Variansi** (`W10` hal. 14 & 16): `f = s₁²/s₂² = 1,6235 > F_atas = 1,6085` -> **Tolak H₀ (`σ₁² ≠ σ₂²`)** -> resmi masuk **Kasus (e): Uji `t'`** dengan notasi `t'` dan `v`. |
| **Uji Hipotesis 2 (Proporsi)** | Notasi `Z`, `p₀(1-p₀)` | Notasi resmi dosen `z = (p̂ − p₀) / √(p₀ q₀ / n)`, `q₀ = 1 − p₀`, batas kritis `z > 1,645`, dan 6 tahap `W10` hal. 10. |
| **One-Way ANOVA (`energy`)** | Notasi `SSB/SSW`, `MSB/MSW`, `df`, hitung dari deviasi kuadrat | Notasi resmi `W12`: **`SST`, `SSK`, `SSE`, `MSK`, `MSE = S²`, `v₁`, `v₂`**, rumus jalan pintas pakai **`T•ⱼ`, `T••`, `∑∑yᵢⱼ²`** untuk ukuran sampel berbeda (`nⱼ`); tabel `Sumber Variansi | SS | v | MS | F_hitung` (`Perlakuan`, `Error`, `Total`); Tukey HSD diposisikan sebagai uji lanjut pelengkap Python. |
| **Chi-Square Independensi** | Notasi `Oᵢⱼ, Eᵢⱼ`, `c`, `df` | Notasi resmi `W11`: **`oᵢⱼ, eᵢⱼ`, `r`, `k`, `v = (r − 1)(k − 1)`, `χ²_(α ; v)`**, tabel 6 kolom `Sel | o | e | o − e | (o − e)² | (o − e)² / e`. |
| **Korelasi & Regresi** | Label "Lemah/Sedang", tanpa uji t korelasi manual | Label resmi Walpole `W13` (**Sangat rendah / Rendah / Cukup / Kuat / Sangat kuat**), tambah komponen manual `∑x, ∑y, ∑x², ∑y², ∑xy, Sₓₓ, Sᵧᵧ, Sₓᵧ` serta **Uji t Korelasi** (`t = r√(n−2)/√(1−r²)`, `v = n − 2`) + **Lembar 6** pada panduan tulis tangan; notasi regresi `ŷ = a + b₁x₁ + ...`, `SST = SSR + SSE`, `Sₑ = √MSE`. |

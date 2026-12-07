<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Ruang Belajar INFORMATIKA - Microsoft Excel (Kelas VIII)</title>
    <!-- Tailwind CSS -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- Google Fonts: Inter -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
    <!-- Font Awesome Icons -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <style>
        body {
            font-family: 'Inter', sans-serif;
            background-color: #f8fafc;
        }
        /* Simulasi Tampilan Sel Excel */
        .excel-grid th, .excel-grid td {
            border: 1px solid #cbd5e1;
            padding: 6px 10px;
            font-size: 0.85rem;
        }
        .excel-grid th {
            background-color: #e2e8f0;
            color: #334155;
            font-weight: 700;
            text-align: center;
        }
        .excel-formula {
            font-family: 'Courier New', Courier, monospace;
            background-color: #ecfdf5;
            color: #065f46;
            padding: 2px 6px;
            border-radius: 4px;
            border: 1px solid #a7f3d0;
            font-weight: 700;
        }
        .tab-active {
            background-color: #047857;
            color: #ffffff;
            box-shadow: 0 4px 6px -1px rgba(4, 120, 87, 0.25);
        }
        .fade-in {
            animation: fadeIn 0.25s ease-in-out;
        }
        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(6px); }
            to { opacity: 1; transform: translateY(0); }
        }
    </style>
</head>
<body class="text-slate-800 min-h-screen flex flex-col">

    <!-- Navbar Utama -->
    <header class="bg-gradient-to-r from-emerald-900 via-emerald-800 to-teal-700 text-white shadow-lg sticky top-0 z-40">
        <div class="max-w-6xl mx-auto px-4 sm:px-6 py-4">
            <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
                <div class="flex items-center gap-3">
                    <div class="w-11 h-11 rounded-xl bg-white/15 backdrop-blur-sm border border-emerald-300/30 flex items-center justify-center shrink-0">
                        <i class="fa-solid fa-file-excel text-2xl text-emerald-200"></i>
                    </div>
                    <div>
                        <div class="flex items-center gap-2">
                            <span class="text-[11px] font-bold uppercase tracking-wider px-2 py-0.5 rounded bg-emerald-950/60 text-emerald-200 border border-emerald-400/20">
                                Kelas VIII • SMP
                            </span>
                            <span class="text-[11px] text-emerald-200 hidden sm:inline">• Belajar Mandiri & Evaluasi</span>
                        </div>
                        <h1 class="text-lg sm:text-xl font-extrabold tracking-tight leading-tight">
                            Ruang Belajar <span class="text-amber-300">INFORMATIKA</span>
                        </h1>
                        <p class="text-xs text-emerald-100">Materi Pokok: Aplikasi Pengolah Angka (Microsoft Excel)</p>
                    </div>
                </div>

                <!-- Navigasi Tab -->
                <nav class="flex items-center gap-1.5 bg-emerald-950/40 p-1.5 rounded-xl border border-emerald-400/20 overflow-x-auto">
                    <button onclick="switchTab('materi')" id="nav-materi" class="nav-btn tab-active px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition flex items-center gap-2 whitespace-nowrap cursor-pointer">
                        <i class="fa-solid fa-book-open"></i>
                        <span>1. Materi Belajar</span>
                    </button>
                    <button onclick="switchTab('contoh')" id="nav-contoh" class="nav-btn text-emerald-100 hover:bg-white/10 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition flex items-center gap-2 whitespace-nowrap cursor-pointer">
                        <i class="fa-solid fa-lightbulb"></i>
                        <span>2. Contoh & Langkah</span>
                    </button>
                    <button onclick="switchTab('kuis')" id="nav-kuis" class="nav-btn text-emerald-100 hover:bg-white/10 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition flex items-center gap-2 whitespace-nowrap cursor-pointer">
                        <i class="fa-solid fa-pen-to-square"></i>
                        <span>3. Evaluasi (32 Bank Soal)</span>
                    </button>
                    <button onclick="switchTab('progres')" id="nav-progres" class="nav-btn text-emerald-100 hover:bg-white/10 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition flex items-center gap-2 whitespace-nowrap cursor-pointer">
                        <i class="fa-solid fa-chart-line"></i>
                        <span>4. Progres Saya</span>
                    </button>
                </nav>
            </div>
        </div>
    </header>

    <!-- Konten Utama -->
    <main class="flex-grow max-w-6xl w-full mx-auto px-4 sm:px-6 py-6 sm:py-8">

        <!-- =============================================================== -->
        <!-- TAB 1: MATERI BELAJAR MANDIRI                                   -->
        <!-- =============================================================== -->
        <section id="tab-materi" class="tab-content fade-in space-y-6">
            <!-- Banner Pengantar & Progres Membaca -->
            <div class="bg-white rounded-2xl p-6 shadow-sm border border-slate-200 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4">
                <div>
                    <h2 class="text-xl font-bold text-slate-900">Modul Belajar Mandiri Microsoft Excel</h2>
                    <p class="text-sm text-slate-600 mt-1">Pelajari setiap bab di bawah ini secara berurutan dan tandai selesai untuk mencatat progres belajarmu.</p>
                </div>
                <div class="bg-emerald-50 border border-emerald-200 rounded-xl px-4 py-3 shrink-0 w-full sm:w-auto">
                    <div class="flex items-center justify-between gap-4 text-xs font-bold text-emerald-900 mb-1.5">
                        <span>Progres Modul</span>
                        <span id="modulProgressText">0 / 5 Bab Selesai</span>
                    </div>
                    <div class="w-full sm:w-44 h-2.5 bg-emerald-200 rounded-full overflow-hidden">
                        <div id="modulProgressBar" class="h-full bg-emerald-600 transition-all duration-300" style="width: 0%"></div>
                    </div>
                </div>
            </div>

            <!-- Daftar Bab Materi (Accordion / Cards) -->
            <div id="materiContainer" class="space-y-4">
                <!-- Di-render otomatis melalui JavaScript -->
            </div>

            <div class="flex justify-end pt-2">
                <button onclick="switchTab('contoh')" class="px-6 py-3 bg-emerald-700 hover:bg-emerald-800 text-white font-bold rounded-xl shadow-md transition flex items-center gap-2 cursor-pointer">
                    <span>Lanjut ke Contoh Soal Bertahap</span>
                    <i class="fa-solid fa-arrow-right"></i>
                </button>
            </div>
        </section>

        <!-- =============================================================== -->
        <!-- TAB 2: CONTOH SOAL & PEMBAHASAN BERTAHAP                         -->
        <!-- =============================================================== -->
        <section id="tab-contoh" class="tab-content hidden fade-in space-y-6">
            <div class="bg-white rounded-2xl p-6 shadow-sm border border-slate-200">
                <h2 class="text-xl font-bold text-slate-900">Contoh Soal & Pembahasan Bertahap</h2>
                <p class="text-sm text-slate-600 mt-1">Pahami cara menganalisis soal Microsoft Excel langkah demi langkah sebelum mengerjakan evaluasi.</p>
            </div>

            <div id="contohContainer" class="space-y-6">
                <!-- Di-render otomatis melalui JavaScript -->
            </div>

            <div class="flex justify-between items-center pt-2">
                <button onclick="switchTab('materi')" class="px-5 py-2.5 bg-slate-200 hover:bg-slate-300 text-slate-800 font-semibold rounded-xl transition flex items-center gap-2 cursor-pointer">
                    <i class="fa-solid fa-arrow-left"></i>
                    <span>Kembali ke Materi</span>
                </button>
                <button onclick="switchTab('kuis')" class="px-6 py-3 bg-emerald-700 hover:bg-emerald-800 text-white font-bold rounded-xl shadow-md transition flex items-center gap-2 cursor-pointer">
                    <span>Mulai Latihan / Evaluasi</span>
                    <i class="fa-solid fa-play"></i>
                </button>
            </div>
        </section>

        <!-- =============================================================== -->
        <!-- TAB 3: EVALUASI / KUIS INTERAKTIF                               -->
        <!-- =============================================================== -->
        <section id="tab-kuis" class="tab-content hidden fade-in">
            
            <!-- Layar Persiapan Kuis -->
            <div id="quizSetup" class="bg-white rounded-2xl p-6 sm:p-8 shadow-sm border border-slate-200 max-w-2xl mx-auto">
                <div class="text-center mb-6">
                    <div class="w-16 h-16 bg-emerald-100 text-emerald-700 rounded-2xl flex items-center justify-center mx-auto mb-3 text-3xl">
                        <i class="fa-solid fa-clipboard-question"></i>
                    </div>
                    <h2 class="text-2xl font-extrabold text-slate-900">Evaluasi Mandiri Microsoft Excel</h2>
                    <p class="text-sm text-slate-600 mt-1">Soal dan urutan pilihan jawaban (A, B, C, D) diacak otomatis setiap sesi.</p>
                </div>

                <div class="space-y-4 bg-slate-50 p-5 rounded-xl border border-slate-200 mb-6">
                    <div>
                        <label class="block text-xs font-bold uppercase tracking-wider text-slate-600 mb-1.5">Nama Lengkap Siswa</label>
                        <input type="text" id="studentName" placeholder="Masukkan nama lengkapmu..." 
                            class="w-full px-4 py-2.5 bg-white border border-slate-300 rounded-xl text-sm font-semibold focus:ring-2 focus:ring-emerald-500 outline-none">
                    </div>

                    <div>
                        <label class="block text-xs font-bold uppercase tracking-wider text-slate-600 mb-1.5">Pilih Jumlah Soal Evaluasi</label>
                        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
                            <label class="cursor-pointer">
                                <input type="radio" name="quizCount" value="20" checked class="peer sr-only">
                                <div class="p-3.5 rounded-xl border-2 border-slate-200 bg-white peer-checked:border-emerald-600 peer-checked:bg-emerald-50 transition">
                                    <div class="font-bold text-slate-900 text-sm">20 Soal (Standar Evaluasi)</div>
                                    <div class="text-xs text-slate-500 mt-0.5">Diambil acak dari 32 bank soal</div>
                                </div>
                            </label>
                            <label class="cursor-pointer">
                                <input type="radio" name="quizCount" value="32" class="peer sr-only">
                                <div class="p-3.5 rounded-xl border-2 border-slate-200 bg-white peer-checked:border-emerald-600 peer-checked:bg-emerald-50 transition">
                                    <div class="font-bold text-slate-900 text-sm">32 Soal (Semua Bank Soal)</div>
                                    <div class="text-xs text-slate-500 mt-0.5">Latihan tuntas seluruh bank soal</div>
                                </div>
                            </label>
                        </div>
                    </div>

                    <!-- Tombol Ulangi Soal Salah jika ada riwayat soal salah -->
                    <div id="retryWrongBox" class="hidden pt-2 border-t border-slate-200">
                        <div class="flex items-center justify-between bg-amber-50 border border-amber-200 rounded-xl p-3.5">
                            <div>
                                <div class="text-xs font-bold text-amber-900">Mode Perbaikan Tersedia!</div>
                                <div id="retryWrongDesc" class="text-xs text-amber-700">Kamu memiliki 0 soal yang pernah salah dijawab.</div>
                            </div>
                            <button type="button" onclick="startQuiz('wrong')" class="px-3.5 py-2 bg-amber-600 hover:bg-amber-700 text-white text-xs font-bold rounded-lg transition cursor-pointer shrink-0">
                                Ulangi Soal Salah
                            </button>
                        </div>
                    </div>
                </div>

                <button type="button" onclick="startQuiz('normal')" class="w-full py-3.5 px-6 bg-emerald-700 hover:bg-emerald-800 text-white font-extrabold rounded-xl shadow-lg shadow-emerald-700/20 transition flex items-center justify-center gap-2 cursor-pointer">
                    <i class="fa-solid fa-play"></i>
                    <span>MULAI MENGERJAKAN SOAL</span>
                </button>
            </div>

            <!-- Layar Pengerjaan Kuis -->
            <div id="quizActive" class="hidden space-y-5">
                <!-- Bar Status Atas -->
                <div class="bg-white rounded-2xl p-4 shadow-sm border border-slate-200 flex flex-wrap items-center justify-between gap-3">
                    <div class="flex items-center gap-3">
                        <span id="quizModeBadge" class="px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-bold">Mode Evaluasi</span>
                        <span id="quizQuestionCounter" class="text-sm font-bold text-slate-700">Soal 1 dari 20</span>
                    </div>
                    <div class="flex items-center gap-3">
                        <span id="quizAnsweredCount" class="text-xs font-semibold text-slate-500">Terjawab: 0 / 20</span>
                        <button type="button" onclick="confirmSubmitQuiz()" class="px-4 py-2 bg-blue-700 hover:bg-blue-800 text-white text-xs font-bold rounded-xl transition cursor-pointer">
                            Selesai & Koreksi
                        </button>
                    </div>
                </div>

                <!-- Navigasi Nomor Soal -->
                <div class="bg-white rounded-2xl p-4 shadow-sm border border-slate-200">
                    <div class="text-xs font-bold text-slate-500 uppercase mb-2">Navigasi Nomor Soal:</div>
                    <div id="questionNavGrid" class="flex flex-wrap gap-1.5">
                        <!-- Tombol nomor 1..N -->
                    </div>
                </div>

                <!-- Kartu Soal Aktif -->
                <div class="bg-white rounded-2xl p-6 sm:p-8 shadow-sm border border-slate-200">
                    <div class="flex items-center justify-between mb-3">
                        <span id="activeQCategory" class="text-xs font-bold px-2.5 py-1 rounded bg-slate-100 text-slate-600">Kategori</span>
                        <span id="activeQNumber" class="text-xs font-bold text-emerald-700">Nomor #1</span>
                    </div>
                    <div id="activeQText" class="text-base sm:text-lg font-semibold text-slate-900 leading-relaxed mb-6">
                        Teks pertanyaan muncul di sini...
                    </div>
                    <div id="activeQOptions" class="space-y-3">
                        <!-- Pilihan jawaban A, B, C, D -->
                    </div>

                    <!-- Navigasi Sebelumnya / Selanjutnya -->
                    <div class="flex items-center justify-between mt-8 pt-5 border-t border-slate-100">
                        <button type="button" id="btnPrevQ" onclick="prevQuestion()" class="px-4 py-2.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-sm rounded-xl transition flex items-center gap-2 cursor-pointer">
                            <i class="fa-solid fa-chevron-left"></i>
                            <span>Sebelumnya</span>
                        </button>
                        <button type="button" id="btnNextQ" onclick="nextQuestion()" class="px-5 py-2.5 bg-emerald-700 hover:bg-emerald-800 text-white font-semibold text-sm rounded-xl transition flex items-center gap-2 cursor-pointer">
                            <span>Selanjutnya</span>
                            <i class="fa-solid fa-chevron-right"></i>
                        </button>
                    </div>
                </div>
            </div>

            <!-- Modal Konfirmasi Selesai (Pengganti confirm() bawaan browser) -->
            <div id="submitModal" class="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
                <div class="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl">
                    <h3 class="text-lg font-bold text-slate-900">Kumpulkan Jawaban Sekarang?</h3>
                    <p id="submitModalDesc" class="text-sm text-slate-600 mt-2">Pastikan semua soal telah dijawab sebelum dikoreksi.</p>
                    <div class="flex justify-end gap-2.5 mt-6">
                        <button type="button" onclick="closeSubmitModal()" class="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-sm rounded-xl cursor-pointer">
                            Periksa Lagi
                        </button>
                        <button type="button" onclick="finishQuiz()" class="px-5 py-2 bg-emerald-700 hover:bg-emerald-800 text-white font-bold text-sm rounded-xl cursor-pointer">
                            Ya, Koreksi Nilai
                        </button>
                    </div>
                </div>
            </div>

            <!-- Layar Hasil & Pembahasan Lengkap -->
            <div id="quizResult" class="hidden space-y-6">
                <!-- Kartu Skor Utama -->
                <div class="bg-white rounded-2xl p-6 sm:p-8 shadow-sm border border-slate-200 text-center">
                    <div id="scoreBadgeIcon" class="w-16 h-16 rounded-2xl mx-auto flex items-center justify-center text-3xl mb-3 bg-emerald-100 text-emerald-700">
                        <i class="fa-solid fa-award"></i>
                    </div>
                    <h2 class="text-2xl font-extrabold text-slate-900">Hasil Evaluasi Belajar</h2>
                    <p id="resultStudentInfo" class="text-sm text-slate-500 mt-1">Siswa Kelas VIII</p>

                    <div class="my-6 inline-block px-8 py-4 rounded-2xl bg-slate-50 border border-slate-200">
                        <div class="text-xs font-bold uppercase tracking-wider text-slate-500">Nilai Akhir Kamu</div>
                        <div id="finalScoreDisplay" class="text-5xl font-black text-emerald-700 mt-1">100</div>
                        <div id="finalPredicate" class="text-xs font-bold mt-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 inline-block">Sangat Baik (Tuntas)</div>
                    </div>

                    <div class="grid grid-cols-3 gap-3 max-w-md mx-auto text-center mb-6">
                        <div class="p-3 rounded-xl bg-emerald-50 border border-emerald-200">
                            <div class="text-xs text-emerald-700 font-semibold">Benar</div>
                            <div id="resCorrectCount" class="text-xl font-extrabold text-emerald-800">0</div>
                        </div>
                        <div class="p-3 rounded-xl bg-rose-50 border border-rose-200">
                            <div class="text-xs text-rose-700 font-semibold">Salah</div>
                            <div id="resWrongCount" class="text-xl font-extrabold text-rose-800">0</div>
                        </div>
                        <div class="p-3 rounded-xl bg-slate-100 border border-slate-200">
                            <div class="text-xs text-slate-600 font-semibold">Total Soal</div>
                            <div id="resTotalCount" class="text-xl font-extrabold text-slate-800">20</div>
                        </div>
                    </div>

                    <div class="flex flex-wrap items-center justify-center gap-3">
                        <button type="button" id="btnRetryWrongResult" onclick="startQuiz('wrong')" class="hidden px-5 py-2.5 bg-amber-600 hover:bg-amber-700 text-white font-bold text-sm rounded-xl shadow transition flex items-center gap-2 cursor-pointer">
                            <i class="fa-solid fa-rotate-right"></i>
                            <span>Ulangi Soal yang Salah</span>
                        </button>
                        <button type="button" onclick="resetToSetup()" class="px-5 py-2.5 bg-emerald-700 hover:bg-emerald-800 text-white font-bold text-sm rounded-xl shadow transition flex items-center gap-2 cursor-pointer">
                            <i class="fa-solid fa-shuffle"></i>
                            <span>Sesi Baru (Acak Ulang)</span>
                        </button>
                        <button type="button" onclick="switchTab('progres')" class="px-5 py-2.5 bg-slate-800 hover:bg-slate-900 text-white font-semibold text-sm rounded-xl transition flex items-center gap-2 cursor-pointer">
                            <i class="fa-solid fa-chart-line"></i>
                            <span>Lihat Riwayat Progres</span>
                        </button>
                    </div>
                </div>

                <!-- Pembahasan Detail Setiap Soal -->
                <div class="bg-white rounded-2xl p-6 shadow-sm border border-slate-200">
                    <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-slate-100 pb-4 mb-5">
                        <div>
                            <h3 class="text-lg font-bold text-slate-900">Kunci Jawaban & Pembahasan Lengkap</h3>
                            <p class="text-xs text-slate-500">Pelajari pembahasan berikut untuk memahami konsep rumus dan fungsi Excel dengan tepat.</p>
                        </div>
                        <div class="flex gap-2">
                            <button type="button" onclick="filterReview('all')" class="px-3 py-1.5 text-xs font-bold rounded-lg bg-slate-200 text-slate-800 cursor-pointer">Semua</button>
                            <button type="button" onclick="filterReview('wrong')" class="px-3 py-1.5 text-xs font-bold rounded-lg bg-rose-100 text-rose-800 cursor-pointer">Hanya yang Salah</button>
                        </div>
                    </div>
                    <div id="reviewContainer" class="space-y-4">
                        <!-- Daftar pembahasan di-render lewat JS -->
                    </div>
                </div>
            </div>
        </section>

        <!-- =============================================================== -->
        <!-- TAB 4: PROGRES BELAJAR PADA PERANGKAT SISWA                     -->
        <!-- =============================================================== -->
        <section id="tab-progres" class="tab-content hidden fade-in space-y-6">
            <div class="bg-white rounded-2xl p-6 shadow-sm border border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                <div>
                    <h2 class="text-xl font-bold text-slate-900">Catatan Progres Belajar Perangkat</h2>
                    <p class="text-sm text-slate-600 mt-1">Data tersimpan otomatis di browser perangkatmu secara lokal (offline-ready).</p>
                </div>
                <button type="button" onclick="openResetProgressModal()" class="px-4 py-2 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-xs font-bold rounded-xl transition flex items-center gap-2 self-start sm:self-auto cursor-pointer">
                    <i class="fa-solid fa-trash-can"></i>
                    <span>Reset Data Progres</span>
                </button>
            </div>

            <!-- Ringkasan Statistik -->
            <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <div class="text-xs font-bold text-slate-500 uppercase">Materi Selesai</div>
                    <div id="statMateriDone" class="text-2xl font-black text-emerald-700 mt-1">0 / 5 Bab</div>
                    <div class="text-xs text-slate-400 mt-1">Modul Belajar Mandiri</div>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <div class="text-xs font-bold text-slate-500 uppercase">Total Sesi Evaluasi</div>
                    <div id="statTotalSessions" class="text-2xl font-black text-blue-700 mt-1">0 Kali</div>
                    <div class="text-xs text-slate-400 mt-1">Latihan dikerjakan</div>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <div class="text-xs font-bold text-slate-500 uppercase">Nilai Tertinggi</div>
                    <div id="statHighestScore" class="text-2xl font-black text-amber-600 mt-1">-</div>
                    <div class="text-xs text-slate-400 mt-1">Skor terbaikmu</div>
                </div>
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
                    <div class="text-xs font-bold text-slate-500 uppercase">Daftar Soal Salah</div>
                    <div id="statWrongBankCount" class="text-2xl font-black text-rose-600 mt-1">0 Soal</div>
                    <div class="text-xs text-slate-400 mt-1">Siap diulang untuk perbaikan</div>
                </div>
            </div>

            <!-- Tabel Riwayat Nilai -->
            <div class="bg-white rounded-2xl p-6 shadow-sm border border-slate-200">
                <h3 class="text-base font-bold text-slate-900 mb-4">Riwayat Pengerjaan Evaluasi</h3>
                <div class="overflow-x-auto">
                    <table class="w-full text-left border-collapse text-xs sm:text-sm">
                        <thead>
                            <tr class="bg-slate-100 text-slate-700 border-b border-slate-200">
                                <th class="py-3 px-4 font-bold">Waktu Selesai</th>
                                <th class="py-3 px-4 font-bold">Nama Siswa</th>
                                <th class="py-3 px-4 font-bold">Mode / Jumlah</th>
                                <th class="py-3 px-4 font-bold text-center">Benar / Salah</th>
                                <th class="py-3 px-4 font-bold text-center">Nilai</th>
                            </tr>
                        </thead>
                        <tbody id="historyTableBody" class="divide-y divide-slate-100">
                            <!-- Riwayat di-render lewat JS -->
                        </tbody>
                    </table>
                </div>
            </div>
        </section>

        <!-- Modal Reset Progres -->
        <div id="resetModal" class="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
            <div class="bg-white rounded-2xl max-w-md w-full p-6 shadow-2xl">
                <h3 class="text-lg font-bold text-slate-900">Hapus Semua Progres Belajar?</h3>
                <p class="text-sm text-slate-600 mt-2">Riwayat nilai, status baca materi, dan daftar soal salah di perangkat ini akan dihapus permanen.</p>
                <div class="flex justify-end gap-2.5 mt-6">
                    <button type="button" onclick="closeResetModal()" class="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-sm rounded-xl cursor-pointer">
                        Batal
                    </button>
                    <button type="button" onclick="confirmResetProgress()" class="px-5 py-2 bg-rose-600 hover:bg-rose-700 text-white font-bold text-sm rounded-xl cursor-pointer">
                        Ya, Hapus Semua
                    </button>
                </div>
            </div>
        </div>

    </main>

    <!-- Toast Notification -->
    <div id="toast" class="fixed bottom-5 right-5 z-50 transform translate-y-20 opacity-0 transition-all duration-300 bg-slate-900 text-white px-4 py-3 rounded-xl shadow-xl flex items-center gap-2.5 text-xs sm:text-sm font-medium">
        <i class="fa-solid fa-circle-check text-emerald-400"></i>
        <span id="toastText">Notifikasi</span>
    </div>

    <!-- Footer -->
    <footer class="bg-white border-t border-slate-200 py-4 mt-10">
        <div class="max-w-6xl mx-auto px-4 text-center text-xs text-slate-500">
            <strong>Ruang Belajar INFORMATIKA</strong> • Materi Microsoft Excel Kelas VIII SMP • Aplikasi Pembelajaran Mandiri Offline-Ready
        </div>
    </footer>

    <!-- =================================================================== -->
    <!-- SCRIPT UTAMA: MATERI, CONTOH BERTAHAP, 32 BANK SOAL, & ENGINE KUIS  -->
    <!-- =================================================================== -->
    <script>
        // =================================================================
        // 1. DATA MATERI LENGKAP (5 BAB MANDIRI)
        // =================================================================
        const materiData = [
            {
                id: "bab1",
                judul: "Bab 1: Mengenal Microsoft Excel & Struktur Lembar Kerja",
                ringkasan: "Pengertian spreadsheet, Workbook, Worksheet, Cell, Range, dan komponen utama jendela kerja Excel.",
                konten: `
                    <p class="mb-3"><strong>Microsoft Excel</strong> adalah program aplikasi pengolah angka (<em>spreadsheet</em>) yang digunakan untuk mengolah data numerik, membuat tabel perhitungan otomatis, analisis statistik, hingga menyajikan grafik.</p>
                    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 my-4">
                        <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
                            <h4 class="font-bold text-emerald-800 text-sm mb-1"><i class="fa-solid fa-folder-open mr-1.5"></i>Workbook & Worksheet</h4>
                            <p class="text-xs text-slate-600 leading-relaxed"><strong>Workbook</strong> adalah satu file dokumen Excel utuh (ekstensi <code class="bg-slate-200 px-1 rounded">.xlsx</code>). Di dalam satu Workbook terdapat beberapa lembar kerja yang disebut <strong>Worksheet</strong> (Sheet1, Sheet2, dst).</p>
                        </div>
                        <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
                            <h4 class="font-bold text-emerald-800 text-sm mb-1"><i class="fa-solid fa-table-cells mr-1.5"></i>Column, Row, Cell & Range</h4>
                            <p class="text-xs text-slate-600 leading-relaxed"><strong>Column (Kolom)</strong> ditandai huruf (A, B, C...). <strong>Row (Baris)</strong> ditandai angka (1, 2, 3...). Pertemuan kolom dan baris disebut <strong>Cell (Sel)</strong>, misal <span class="excel-formula">B3</span>. Kumpulan beberapa sel yang diblok disebut <strong>Range</strong>, misal <span class="excel-formula">A1:C5</span>.</p>
                        </div>
                    </div>
                    <ul class="list-disc pl-5 text-xs sm:text-sm space-y-1.5 text-slate-700">
                        <li><strong>Name Box:</strong> Kotak di pojok kiri atas yang menampilkan alamat sel yang sedang aktif.</li>
                        <li><strong>Formula Bar:</strong> Bilah panjang untuk melihat, mengetik, atau mengedit isi maupun rumus pada sel aktif.</li>
                        <li><strong>Aturan Wajib Rumus:</strong> Setiap penulisan rumus atau fungsi di Excel <strong>wajib diawali tanda sama dengan (<span class="excel-formula">=</span>)</strong>.</li>
                    </ul>
                `
            },
            {
                id: "bab2",
                judul: "Bab 2: Operator Matematika & Referensi Sel (Relatif vs Absolut)",
                ringkasan: "Urutan perhitungan aritmatika di Excel serta cara mengunci sel menggunakan tanda dolar ($).",
                konten: `
                    <p class="mb-3">Excel menggunakan simbol operator khusus untuk melakukan perhitungan matematika dan mengikuti urutan prioritas (<strong>PEMDAS</strong>: Kurung, Pangkat, Kali/Bagi, Tambah/Kurang).</p>
                    <div class="overflow-x-auto my-3">
                        <table class="w-full text-xs border-collapse border border-slate-300">
                            <thead class="bg-emerald-800 text-white">
                                <tr>
                                    <th class="p-2 border border-emerald-700">Operasi</th>
                                    <th class="p-2 border border-emerald-700">Simbol Excel</th>
                                    <th class="p-2 border border-emerald-700">Contoh Penulisan</th>
                                    <th class="p-2 border border-emerald-700">Hasil</th>
                                </tr>
                            </thead>
                            <tbody class="bg-white">
                                <tr><td class="p-2 border">Penjumlahan & Pengurangan</td><td class="p-2 border text-center font-bold">+ dan -</td><td class="p-2 border"><span class="excel-formula">=15+5-3</span></td><td class="p-2 border text-center">17</td></tr>
                                <tr><td class="p-2 border">Perkalian & Pembagian</td><td class="p-2 border text-center font-bold">* dan /</td><td class="p-2 border"><span class="excel-formula">=20/4*2</span></td><td class="p-2 border text-center">10</td></tr>
                                <tr><td class="p-2 border">Perpangkatan</td><td class="p-2 border text-center font-bold">^</td><td class="p-2 border"><span class="excel-formula">=3^2</span></td><td class="p-2 border text-center">9</td></tr>
                            </tbody>
                        </table>
                    </div>
                    <div class="bg-amber-50 border border-amber-200 rounded-xl p-3.5 text-xs text-slate-700 mt-3">
                        <strong class="text-amber-900 block mb-1">Mengunci Alamat Sel (Referensi Absolut):</strong>
                        Saat menyalin rumus ke bawah (<em>AutoFill</em>), alamat sel biasa (<span class="excel-formula">B2</span>) akan ikut bergeser menjadi B3, B4 (<strong>Referensi Relatif</strong>). Jika kita ingin mengunci sel agar tetap (misalnya sel tarif pajak di B1), tambahkan tanda dolar atau tekan tombol <strong>F4</strong> sehingga menjadi <span class="excel-formula">$B$1</span> (<strong>Referensi Absolut</strong>).
                    </div>
                `
            },
            {
                id: "bab3",
                judul: "Bab 3: Fungsi Statistik Dasar (SUM, AVERAGE, MAX, MIN, COUNT)",
                ringkasan: "Lima fungsi wajib untuk mengolah daftar nilai siswa atau data keuangan.",
                konten: `
                    <p class="mb-3">Fungsi statistik mempermudah pengolahan data dalam jumlah banyak tanpa harus menjumlahkan sel satu per satu.</p>
                    <div class="space-y-2 text-xs sm:text-sm">
                        <div class="p-3 bg-slate-50 rounded-lg border border-slate-200">
                            <span class="excel-formula">=SUM(range)</span> : Menjumlahkan seluruh nilai angka dalam range. Contoh: <span class="excel-formula">=SUM(B2:B10)</span>
                        </div>
                        <div class="p-3 bg-slate-50 rounded-lg border border-slate-200">
                            <span class="excel-formula">=AVERAGE(range)</span> : Menghitung nilai rata-rata dari sekumpulan angka. Contoh: <span class="excel-formula">=AVERAGE(B2:B10)</span>
                        </div>
                        <div class="p-3 bg-slate-50 rounded-lg border border-slate-200">
                            <span class="excel-formula">=MAX(range)</span> & <span class="excel-formula">=MIN(range)</span> : Mencari nilai tertinggi (MAX) dan nilai terendah (MIN).
                        </div>
                        <div class="p-3 bg-slate-50 rounded-lg border border-slate-200">
                            <span class="excel-formula">=COUNT(range)</span> : Menghitung banyaknya sel yang berisi <strong>data angka</strong>. (Gunakan <span class="excel-formula">=COUNTA(range)</span> untuk menghitung semua sel yang tidak kosong, termasuk teks).
                        </div>
                    </div>
                `
            },
            {
                id: "bab4",
                judul: "Bab 4: Fungsi Logika (IF, AND, OR) & Fungsi Bersyarat (COUNTIF, SUMIF)",
                ringkasan: "Membuat keputusan otomatis (Tuntas/Remedial) dan menghitung data berdasarkan kriteria tertentu.",
                konten: `
                    <p class="mb-2"><strong>1. Fungsi Logika IF:</strong> Menguji suatu syarat/kondisi. Jika terpenuhi (TRUE) jalankan nilai pertama, jika tidak (FALSE) jalankan nilai kedua.</p>
                    <p class="mb-3 text-xs bg-slate-100 p-2.5 rounded-lg border border-slate-200">
                        Struktur: <span class="excel-formula">=IF(syarat; "Jika_Benar"; "Jika_Salah")</span><br>
                        Contoh: <span class="excel-formula">=IF(C2>=75; "TUNTAS"; "REMEDIAL")</span> &rarr; Jika nilai di C2 minimal 75, muncul teks TUNTAS. <em>(Catatan: Teks dalam rumus wajib diapit tanda kutip ganda <code class="font-bold">"..."</code>)</em>.
                    </p>
                    <p class="mb-2"><strong>2. Fungsi Gabungan AND & OR:</strong></p>
                    <ul class="list-disc pl-5 text-xs sm:text-sm space-y-1 mb-3">
                        <li><span class="excel-formula">=AND(syarat1; syarat2)</span> menghasilkan TRUE hanya jika <strong>SEMUA</strong> syarat terpenuhi.</li>
                        <li><span class="excel-formula">=OR(syarat1; syarat2)</span> menghasilkan TRUE jika <strong>SALAH SATU</strong> saja syarat terpenuhi.</li>
                    </ul>
                    <p class="mb-2"><strong>3. Fungsi Bersyarat COUNTIF & SUMIF:</strong></p>
                    <ul class="list-disc pl-5 text-xs sm:text-sm space-y-1">
                        <li><span class="excel-formula">=COUNTIF(E2:E30; "TUNTAS")</span> : Menghitung berapa banyak siswa yang berstatus "TUNTAS".</li>
                        <li><span class="excel-formula">=SUMIF(C2:C30; "VIII-A"; D2:D30)</span> : Menjumlahkan nilai di kolom D khusus untuk kelas "VIII-A".</li>
                    </ul>
                `
            },
            {
                id: "bab5",
                judul: "Bab 5: Fungsi Teks, Pembacaan Tabel (VLOOKUP/HLOOKUP) & Pesan Error",
                ringkasan: "Mengolah karakter teks, mengambil data dari tabel referensi, serta mengenali arti pesan kesalahan Excel.",
                konten: `
                    <div class="grid grid-cols-1 md:grid-cols-2 gap-3 mb-4 text-xs">
                        <div class="p-3 bg-slate-50 rounded-xl border border-slate-200">
                            <h4 class="font-bold text-slate-900 mb-1.5">Fungsi Pengolah Teks:</h4>
                            <ul class="space-y-1">
                                <li><span class="excel-formula">=LEFT(teks; n)</span> : Ambil <em>n</em> huruf dari kiri.</li>
                                <li><span class="excel-formula">=RIGHT(teks; n)</span> : Ambil <em>n</em> huruf dari kanan.</li>
                                <li><span class="excel-formula">=MID(teks; mulai; n)</span> : Ambil <em>n</em> huruf dari posisi tengah ke-<em>mulai</em>.</li>
                                <li><span class="excel-formula">=LEN(teks)</span> : Menghitung jumlah karakter (termasuk spasi).</li>
                            </ul>
                        </div>
                        <div class="p-3 bg-slate-50 rounded-xl border border-slate-200">
                            <h4 class="font-bold text-slate-900 mb-1.5">VLOOKUP vs HLOOKUP:</h4>
                            <p class="leading-relaxed"><strong>VLOOKUP</strong> (Vertical Lookup) mencari data pada tabel referensi yang judul kolomnya tersusun ke samping (data menurun vertikal).<br><strong>HLOOKUP</strong> (Horizontal Lookup) mencari data pada tabel referensi yang judulnya tersusun ke bawah (data mendatar horizontal).</p>
                        </div>
                    </div>
                    <div class="bg-rose-50 border border-rose-200 rounded-xl p-3.5 text-xs">
                        <h4 class="font-bold text-rose-900 mb-1.5">Arti Pesan Error Umum pada Excel:</h4>
                        <ul class="grid grid-cols-1 sm:grid-cols-2 gap-1.5 text-rose-950">
                            <li><strong>#DIV/0!</strong> : Angka dibagi dengan nol (0) atau sel kosong.</li>
                            <li><strong>#NAME?</strong> : Salah ketik nama fungsi atau teks tanpa tanda kutip.</li>
                            <li><strong>#VALUE!</strong> : Tipe data salah (misal teks dijumlahkan dengan angka).</li>
                            <li><strong>######</strong> : Kolom kurang lebar untuk menampilkan angka.</li>
                        </ul>
                    </div>
                `
            }
        ];

        // =================================================================
        // 2. DATA CONTOH SOAL & PEMBAHASAN BERTAHAP (3 STUDI KASUS)
        // =================================================================
        const contohSoalData = [
            {
                nomor: 1,
                topik: "Studi Kasus 1: Perhitungan Nilai & Status Kelulusan (SUM, AVERAGE, IF)",
                tabelHTML: `
                    <table class="excel-grid w-full max-w-lg my-3 bg-white">
                        <thead>
                            <tr><th></th><th>A</th><th>B</th><th>C</th><th>D</th><th>E</th></tr>
                        </thead>
                        <tbody>
                            <tr><th>1</th><td class="font-bold">Nama</td><td class="font-bold">Tugas</td><td class="font-bold">Ujian</td><td class="font-bold">Rata-rata</td><td class="font-bold">Keterangan</td></tr>
                            <tr><th>2</th><td>Andi</td><td class="text-center">80</td><td class="text-center">70</td><td class="text-center bg-amber-50 font-bold">?</td><td class="text-center bg-emerald-50 font-bold">?</td></tr>
                            <tr><th>3</th><td>Budi</td><td class="text-center">60</td><td class="text-center">74</td><td class="text-center">67</td><td class="text-center">REMEDIAL</td></tr>
                        </tbody>
                    </table>
                `,
                pertanyaan: "Berdasarkan tabel di atas, tuliskan rumus yang tepat untuk mengisi sel <strong>D2</strong> (Rata-rata Andi) dan sel <strong>E2</strong> (Keterangan dengan syarat nilai minimal 75 dinyatakan TUNTAS)!",
                langkah: [
                    "<strong>Langkah 1 (Identifikasi Sel Data):</strong> Nilai Tugas Andi berada di sel <code>B2</code> (80) dan nilai Ujian berada di sel <code>C2</code> (70).",
                    "<strong>Langkah 2 (Menentukan Rumus Rata-rata di D2):</strong> Gunakan fungsi <code>AVERAGE</code> untuk rentang B2 sampai C2, diawali tanda sama dengan: <span class='excel-formula'>=AVERAGE(B2:C2)</span>. Hasilnya adalah (80 + 70) / 2 = <strong>75</strong>.",
                    "<strong>Langkah 3 (Menentukan Rumus Logika di E2):</strong> Gunakan fungsi <code>IF</code> untuk menguji sel rata-rata (<code>D2</code>). Syarat tuntas adalah <code>D2>=75</code>. Karena 75 memenuhi syarat <code>>=75</code>, maka rumus <span class='excel-formula'>=IF(D2>=75; \"TUNTAS\"; \"REMEDIAL\")</span> menghasilkan output <strong>TUNTAS</strong>."
                ]
            },
            {
                nomor: 2,
                topik: "Studi Kasus 2: Ekstraksi Kode Kelas Menggunakan Fungsi Teks (MID)",
                tabelHTML: `
                    <div class="inline-block bg-white border border-slate-300 rounded-lg px-4 py-2 my-2 text-sm">
                        Sel <strong>A1</strong> berisi kode peserta ujian: <span class="font-mono font-bold text-blue-800 bg-blue-50 px-2 py-0.5 rounded">SMP49-VIII-012</span>
                    </div>
                `,
                pertanyaan: "Berapakah hasil dari rumus <span class='excel-formula'>=MID(A1; 7; 4)</span>?",
                langkah: [
                    "<strong>Langkah 1 (Pahami Struktur MID):</strong> Rumus <code>=MID(teks; posisi_awal; jumlah_karakter)</code> mengambil sejumlah karakter dari tengah teks.",
                    "<strong>Langkah 2 (Hitung Posisi Tiap Karakter dari Kiri):</strong><br>1=S, 2=M, 3=P, 4=4, 5=9, 6=-, <strong>7=V</strong>, 8=I, 9=I, 10=I, 11=-, dst.",
                    "<strong>Langkah 3 (Ambil 4 Karakter Mulai Posisi ke-7):</strong> Dimulai dari huruf <strong>V</strong> (posisi ke-7), ambil sebanyak 4 karakter ke kanan (V-I-I-I). Jadi hasil akhirnya adalah <strong>VIII</strong>."
                ]
            },
            {
                nomor: 3,
                topik: "Studi Kasus 3: Urutan Prioritas Operator Aritmatika",
                tabelHTML: "",
                pertanyaan: "Jika pada sebuah sel diketikkan rumus <span class='excel-formula'>=12 + 8 / 2 ^ 2 * 3</span>, berapakah angka yang akan ditampilkan oleh Microsoft Excel?",
                langkah: [
                    "<strong>Langkah 1 (Kerjakan Pangkat <code>^</code> Terlebih Dahulu):</strong> Hitung <code>2 ^ 2 = 4</code>. Rumus berubah menjadi <code>=12 + 8 / 4 * 3</code>.",
                    "<strong>Langkah 2 (Kerjakan Pembagian <code>/</code> dan Perkalian <code>*</code> dari Kiri ke Kanan):</strong><br>• <code>8 / 4 = 2</code><br>• <code>2 * 3 = 6</code><br>Rumus kini menjadi <code>=12 + 6</code>.",
                    "<strong>Langkah 3 (Kerjakan Penjumlahan <code>+</code>):</strong> <code>12 + 6 = 18</code>. Jadi nilai akhir yang ditampilkan Excel adalah <strong>18</strong>."
                ]
            }
        ];

        // =================================================================
        // 3. BANK SOAL LENGKAP (32 SOAL INFORMATIKA EXCEL KELAS VIII)
        // =================================================================
        const bankSoal = [
            {
                id: 1,
                kategori: "Konsep Dasar Excel",
                soal: "Perangkat lunak pengolah angka (spreadsheet) buatan Microsoft yang digunakan untuk mengolah data tabel, rumus perhitungan, dan grafik adalah...",
                options: [
                    { text: "Microsoft Excel", correct: true },
                    { text: "Microsoft Word", correct: false },
                    { text: "Microsoft PowerPoint", correct: false },
                    { text: "Microsoft Publisher", correct: false }
                ],
                pembahasan: "Microsoft Excel adalah aplikasi spreadsheet (pengolah angka). Word untuk pengolah kata, PowerPoint untuk presentasi, dan Publisher untuk tata letak publikasi."
            },
            {
                id: 2,
                kategori: "Struktur Lembar Kerja",
                soal: "Perpotongan antara kolom (column) dan baris (row) pada lembar kerja Microsoft Excel disebut...",
                options: [
                    { text: "Cell (Sel)", correct: true },
                    { text: "Range", correct: false },
                    { text: "Workbook", correct: false },
                    { text: "Formula Bar", correct: false }
                ],
                pembahasan: "Cell (Sel) adalah kotak pertemuan antara huruf kolom dan nomor baris, misalnya sel C5."
            },
            {
                id: 3,
                kategori: "Aturan Penulisan Rumus",
                soal: "Setiap penulisan rumus atau fungsi di dalam sel Microsoft Excel wajib diawali dengan tanda...",
                options: [
                    { text: "Sama dengan (=)", correct: true },
                    { text: "Pagar (#)", correct: false },
                    { text: "Kutip ganda (\")", correct: false },
                    { text: "Tanda tanya (?)", correct: false }
                ],
                pembahasan: "Tanda sama dengan (=) memerintahkan Excel untuk menghitung ekspresi matematika atau fungsi di belakangnya, bukan menampilkannya sebagai teks biasa."
            },
            {
                id: 4,
                kategori: "Struktur Lembar Kerja",
                soal: "Sekumpulan sel yang dipilih atau diblok secara bersamaan, misalnya dari sel B2 hingga D8 (ditulis B2:D8), disebut...",
                options: [
                    { text: "Range", correct: true },
                    { text: "Worksheet", correct: false },
                    { text: "Name Box", correct: false },
                    { text: "Header", correct: false }
                ],
                pembahasan: "Range adalah gabungan dua atau lebih sel yang ditandai dengan alamat sel awal dan sel akhir yang dipisahkan titik dua (:)."
            },
            {
                id: 5,
                kategori: "Struktur Lembar Kerja",
                soal: "Bagian pada antarmuka Excel yang berfungsi menampilkan alamat sel yang sedang aktif (misalnya A1) disebut...",
                options: [
                    { text: "Name Box", correct: true },
                    { text: "Formula Bar", correct: false },
                    { text: "Status Bar", correct: false },
                    { text: "Ribbon", correct: false }
                ],
                pembahasan: "Name Box terletak di sebelah kiri Formula Bar dan menunjukkan koordinat sel aktif."
            },
            {
                id: 6,
                kategori: "Operator Matematika",
                soal: "Simbol operator yang digunakan untuk operasi perkalian dan pembagian di Microsoft Excel secara berturut-turut adalah...",
                options: [
                    { text: "* dan /", correct: true },
                    { text: "x dan :", correct: false },
                    { text: "^ dan %", correct: false },
                    { text: "* dan \\", correct: false }
                ],
                pembahasan: "Excel menggunakan tanda bintang (*) untuk perkalian dan garis miring (/) untuk pembagian."
            },
            {
                id: 7,
                kategori: "Operator Matematika",
                soal: "Jika pada sel A1 diketikkan rumus =10 + 4 * 2 ^ 2, berapakah hasil perhitungan yang ditampilkan Excel?",
                options: [
                    { text: "26", correct: true },
                    { text: "56", correct: false },
                    { text: "74", correct: false },
                    { text: "196", correct: false }
                ],
                pembahasan: "Urutan prioritas operator: pangkat dulu (2^2 = 4), lalu perkalian (4 * 4 = 16), terakhir penjumlahan (10 + 16 = 26)."
            },
            {
                id: 8,
                kategori: "Fungsi Statistik",
                soal: "Fungsi yang digunakan untuk menjumlahkan seluruh data angka pada rentang sel C2 sampai C15 adalah...",
                options: [
                    { text: "=SUM(C2:C15)", correct: true },
                    { text: "=COUNT(C2:C15)", correct: false },
                    { text: "=AVERAGE(C2:C15)", correct: false },
                    { text: "=MAX(C2:C15)", correct: false }
                ],
                pembahasan: "SUM (Summation) berfungsi menjumlahkan total angka dalam sebuah range."
            },
            {
                id: 9,
                kategori: "Fungsi Statistik",
                soal: "Untuk mengetahui nilai rata-rata ulangan Informatika siswa yang berada pada sel D2 hingga D32, rumus yang tepat adalah...",
                options: [
                    { text: "=AVERAGE(D2:D32)", correct: true },
                    { text: "=MEDIAN(D2:D32)", correct: false },
                    { text: "=SUM(D2:D32)", correct: false },
                    { text: "=MIN(D2:D32)", correct: false }
                ],
                pembahasan: "AVERAGE menghitung nilai rata-rata aritmatika dari sekumpulan data numerik."
            },
            {
                id: 10,
                kategori: "Fungsi Statistik",
                soal: "Perbedaan utama antara fungsi =COUNT(A1:A10) dan =COUNTA(A1:A10) adalah...",
                options: [
                    { text: "COUNT hanya menghitung sel berisi angka, sedangkan COUNTA menghitung semua sel yang tidak kosong (angka maupun teks)", correct: true },
                    { text: "COUNT menjumlahkan angka, sedangkan COUNTA mencari nilai rata-rata", correct: false },
                    { text: "COUNT menghitung sel kosong, sedangkan COUNTA menghitung sel berwarna", correct: false },
                    { text: "Tidak ada perbedaan, keduanya menghasilkan nilai yang selalu sama", correct: false }
                ],
                pembahasan: "COUNT khusus mencacah sel numerik, sedangkan COUNTA (Count All) mencacah seluruh sel yang terisi data apa pun."
            },
            {
                id: 11,
                kategori: "Fungsi Statistik",
                soal: "Fungsi yang digunakan untuk mencari nilai paling kecil dari sekumpulan data pada sel B3 sampai B20 adalah...",
                options: [
                    { text: "=MIN(B3:B20)", correct: true },
                    { text: "=MAX(B3:B20)", correct: false },
                    { text: "=LOW(B3:B20)", correct: false },
                    { text: "=SMALLEST(B3:B20)", correct: false }
                ],
                pembahasan: "MIN (Minimum) digunakan untuk menemukan nilai terendah dalam suatu rentang data."
            },
            {
                id: 12,
                kategori: "Referensi Sel",
                soal: "Saat menyalin rumus ke baris di bawahnya, kita ingin alamat sel B1 (yang berisi harga satuan) tetap terkunci dan tidak bergeser. Penulisan referensi absolut yang benar adalah...",
                options: [
                    { text: "$B$1", correct: true },
                    { text: "#B#1", correct: false },
                    { text: "&B&1", correct: false },
                    { text: "%B%1", correct: false }
                ],
                pembahasan: "Tanda dolar ($) sebelum nama kolom dan nomor baris ($B$1) mengunci sel secara absolut. Pintasan keyboard-nya adalah tombol F4."
            },
            {
                id: 13,
                kategori: "Referensi Sel",
                soal: "Arti dari penulisan referensi sel campuran $C5 pada sebuah rumus Excel adalah...",
                options: [
                    { text: "Kolom C dikunci tetap, sedangkan baris 5 dapat berubah saat rumus disalin", correct: true },
                    { text: "Baris 5 dikunci tetap, sedangkan kolom C dapat berubah", correct: false },
                    { text: "Kolom C dan baris 5 keduanya dikunci mati", correct: false },
                    { text: "Sel C5 bernilai mata uang Dolar Amerika", correct: false }
                ],
                pembahasan: "Tanda dolar ($) hanya mengunci elemen tepat di belakangnya. Pada $C5, hanya kolom C yang dikunci."
            },
            {
                id: 14,
                kategori: "Fungsi Logika",
                soal: "Diketahui rumus =IF(B2>=75; \"LULUS\"; \"REMEDIAL\"). Jika sel B2 berisi angka 75, maka hasil yang muncul adalah...",
                options: [
                    { text: "LULUS", correct: true },
                    { text: "REMEDIAL", correct: false },
                    { text: "#NAME?", correct: false },
                    { text: "FALSE", correct: false }
                ],
                pembahasan: "Operator >= berarti 'lebih besar dari atau sama dengan'. Karena 75 memenuhi syarat >= 75, maka kondisi bernilai TRUE dan menampilkan 'LULUS'."
            },
            {
                id: 15,
                kategori: "Fungsi Logika",
                soal: "Diketahui sel A1 = 15 dan B1 = 20. Apakah hasil dari rumus logika =AND(A1>10; B1<15)?",
                options: [
                    { text: "FALSE", correct: true },
                    { text: "TRUE", correct: false },
                    { text: "15", correct: false },
                    { text: "#VALUE!", correct: false }
                ],
                pembahasan: "Syarat pertama A1>10 (15>10) adalah TRUE, tetapi syarat kedua B1<15 (20<15) adalah FALSE. Fungsi AND bernilai TRUE hanya jika SEMUA syarat benar."
            },
            {
                id: 16,
                kategori: "Fungsi Logika",
                soal: "Dengan data yang sama (A1 = 15 dan B1 = 20), apakah hasil dari rumus =OR(A1>10; B1<15)?",
                options: [
                    { text: "TRUE", correct: true },
                    { text: "FALSE", correct: false },
                    { text: "20", correct: false },
                    { text: "#N/A", correct: false }
                ],
                pembahasan: "Fungsi OR menghasilkan TRUE apabila minimal SALAH SATU syarat bernilai benar. Karena A1>10 benar, hasilnya TRUE."
            },
            {
                id: 17,
                kategori: "Fungsi Bersyarat",
                soal: "Untuk menghitung berapa banyak siswa yang mendapatkan predikat 'A' pada kolom Keterangan (sel E2:E35), rumus yang paling tepat adalah...",
                options: [
                    { text: "=COUNTIF(E2:E35; \"A\")", correct: true },
                    { text: "=SUMIF(E2:E35; \"A\")", correct: false },
                    { text: "=COUNT(E2:E35; \"A\")", correct: false },
                    { text: "=IF(E2:E35=\"A\")", correct: false }
                ],
                pembahasan: "COUNTIF berfungsi mencacah (menghitung) jumlah sel dalam suatu range yang memenuhi kriteria tertentu."
            },
            {
                id: 18,
                kategori: "Fungsi Bersyarat",
                soal: "Pak Guru ingin menjumlahkan total uang kas khusus dari siswa kelas 'VIII-B' (kolom B berisi kelas, kolom D berisi nominal iuran). Fungsi yang tepat adalah...",
                options: [
                    { text: "=SUMIF(B2:B30; \"VIII-B\"; D2:D30)", correct: true },
                    { text: "=COUNTIF(B2:B30; \"VIII-B\"; D2:D30)", correct: false },
                    { text: "=SUM(B2:B30; \"VIII-B\")", correct: false },
                    { text: "=AVERAGEIF(D2:D30; \"VIII-B\")", correct: false }
                ],
                pembahasan: "SUMIF menjumlahkan nilai pada sum_range (D2:D30) berdasarkan kriteria tertentu pada range kriteria (B2:B30)."
            },
            {
                id: 19,
                kategori: "Fungsi Teks",
                soal: "Jika pada sel A1 tertulis kata 'INFORMATIKA', maka hasil dari rumus =LEFT(A1; 4) adalah...",
                options: [
                    { text: "INFO", correct: true },
                    { text: "TIKA", correct: false },
                    { text: "FORM", correct: false },
                    { text: "INFOR", correct: false }
                ],
                pembahasan: "LEFT(A1; 4) mengambil 4 karakter pertama dari sebelah kiri kata 'INFORMATIKA', yaitu 'INFO'."
            },
            {
                id: 20,
                kategori: "Fungsi Teks",
                soal: "Jika pada sel A1 tertulis kode 'SMPN-49-JKT', berapakah hasil dari rumus =MID(A1; 6; 2)?",
                options: [
                    { text: "49", correct: true },
                    { text: "-4", correct: false },
                    { text: "9-", correct: false },
                    { text: "JK", correct: false }
                ],
                pembahasan: "Posisi karakter: S(1), M(2), P(3), N(4), -(5), 4(6), 9(7). Mengambil 2 karakter mulai posisi ke-6 menghasilkan '49'."
            },
            {
                id: 21,
                kategori: "Fungsi Teks",
                soal: "Fungsi =LEN(\"SMPN 49\") akan menghasilkan angka...",
                options: [
                    { text: "7", correct: true },
                    { text: "6", correct: false },
                    { text: "49", correct: false },
                    { text: "5", correct: false }
                ],
                pembahasan: "LEN menghitung seluruh karakter dalam teks termasuk spasi: S(1), M(2), P(3), N(4), spasi(5), 4(6), 9(7) = 7 karakter."
            },
            {
                id: 22,
                kategori: "Fungsi Teks",
                soal: "Untuk menggabungkan teks pada sel A1 ('Ruang') dan sel B1 ('Belajar') menjadi 'Ruang Belajar' dengan spasi di tengahnya, rumus yang benar adalah...",
                options: [
                    { text: "=CONCATENATE(A1; \" \"; B1)", correct: true },
                    { text: "=A1 + \" \" + B1", correct: false },
                    { text: "=MERGE(A1; B1)", correct: false },
                    { text: "=SUM(A1; B1)", correct: false }
                ],
                pembahasan: "CONCATENATE (atau operator &) digunakan untuk menyambungkan beberapa string teks."
            },
            {
                id: 23,
                kategori: "Pesan Error Excel",
                soal: "Munculnya pesan kesalahan '#DIV/0!' pada sel Excel disebabkan oleh...",
                options: [
                    { text: "Rumus melakukan pembagian dengan angka nol (0) atau sel kosong", correct: true },
                    { text: "Lebar kolom kurang lebar untuk menampilkan angka", correct: false },
                    { text: "Salah menuliskan nama fungsi rumus", correct: false },
                    { text: "File Excel terkena virus", correct: false }
                ],
                pembahasan: "#DIV/0! (Division by Zero) terjadi karena pembagian dengan nol tidak terdefinisi dalam matematika."
            },
            {
                id: 24,
                kategori: "Pesan Error Excel",
                soal: "Seorang siswa menulis rumus =IF(A2>=80; TUNTAS; BELUM) dan muncul error '#NAME?'. Penyebab dan solusinya adalah...",
                options: [
                    { text: "Teks TUNTAS dan BELUM tidak diapit tanda kutip ganda (\"...\")", correct: true },
                    { text: "Tanda titik koma (;) harus diganti tanda pagar (#)", correct: false },
                    { text: "Angka 80 harus ditulis dalam tanda kutip", correct: false },
                    { text: "Kolom A2 harus diubah menjadi huruf kecil", correct: false }
                ],
                pembahasan: "Nilai bertipe teks dalam rumus Excel wajib diapit tanda kutip ganda (\"TUNTAS\"). Tanpa kutip, Excel menganggapnya nama fungsi/range sehingga muncul #NAME?."
            },
            {
                id: 25,
                kategori: "Pesan Error Excel",
                soal: "Jika sebuah sel menampilkan tanda pagar berderet seperti '######', cara mengatasinya adalah...",
                options: [
                    { text: "Melebarkan ukuran kolom agar angka dapat tampil utuh", correct: true },
                    { text: "Menghapus rumus dan mengetik ulang angkanya", correct: false },
                    { text: "Mengubah format angka menjadi teks", correct: false },
                    { text: "Menambahkan tanda dolar di depan rumus", correct: false }
                ],
                pembahasan: "Tanda ###### bukan kesalahan rumus, melainkan kolom terlalu sempit untuk memuat digit angka atau format tanggal."
            },
            {
                id: 26,
                kategori: "Format & Tata Letak",
                soal: "Fitur 'Merge & Center' pada tab Home berfungsi untuk...",
                options: [
                    { text: "Menggabungkan beberapa sel terpilih menjadi satu dan meratakan teks di tengah", correct: true },
                    { text: "Membuat teks panjang turun otomatis ke baris bawah dalam satu sel", correct: false },
                    { text: "Mengurutkan data dari nilai terkecil ke terbesar", correct: false },
                    { text: "Memberikan garis tepi pada seluruh tabel", correct: false }
                ],
                pembahasan: "Merge & Center sering dipakai untuk membuat judul utama tabel agar berada tepat di tengah rentang kolom tabel."
            },
            {
                id: 27,
                kategori: "Format & Tata Letak",
                soal: "Fitur 'Wrap Text' sangat berguna ketika...",
                options: [
                    { text: "Teks dalam satu sel terlalu panjang dan ingin ditampilkan bersusun ke bawah tanpa melebarkan kolom", correct: true },
                    { text: "Ingin memutar arah tulisan menjadi miring 45 derajat", correct: false },
                    { text: "Ingin menyembunyikan baris yang tidak terpakai", correct: false },
                    { text: "Ingin menggabungkan dua sheet berbeda", correct: false }
                ],
                pembahasan: "Wrap Text membungkus teks panjang menjadi beberapa baris di dalam satu sel yang sama."
            },
            {
                id: 28,
                kategori: "Pengolahan Data",
                soal: "Fitur 'Freeze Panes' pada tab View dimanfaatkan saat mengolah tabel berjumlah ratusan baris agar...",
                options: [
                    { text: "Baris judul (header) tabel tetap terlihat di layar saat digulir (scroll) ke bawah", correct: true },
                    { text: "Data tabel terkunci dengan password sehingga tidak bisa diedit", correct: false },
                    { text: "Rumus berhenti menghitung secara otomatis", correct: false },
                    { text: "Tabel otomatis terbagi menjadi beberapa halaman cetak", correct: false }
                ],
                pembahasan: "Freeze Panes membekukan baris teratas atau kolom paling kiri sehingga memudahkan pembacaan data panjang."
            },
            {
                id: 29,
                kategori: "Visualisasi Grafik",
                soal: "Jenis grafik (Chart) yang paling tepat digunakan untuk menyajikan persentase proporsi bagian terhadap keseluruhan (total 100%) adalah...",
                options: [
                    { text: "Pie Chart (Grafik Lingkaran)", correct: true },
                    { text: "Line Chart (Grafik Garis)", correct: false },
                    { text: "Scatter Plot", correct: false },
                    { text: "Stock Chart", correct: false }
                ],
                pembahasan: "Pie Chart membagi lingkaran menjadi juring-juring yang merepresentasikan persentase tiap kategori dari total 100%."
            },
            {
                id: 30,
                kategori: "Pembacaan Tabel",
                soal: "Perbedaan fungsi VLOOKUP dan HLOOKUP terletak pada...",
                options: [
                    { text: "VLOOKUP membaca tabel referensi secara vertikal (judul di atas), sedangkan HLOOKUP membaca secara horizontal (judul di samping kiri)", correct: true },
                    { text: "VLOOKUP hanya untuk angka, sedangkan HLOOKUP hanya untuk huruf", correct: false },
                    { text: "VLOOKUP untuk Excel versi baru, sedangkan HLOOKUP untuk versi lama", correct: false },
                    { text: "VLOOKUP menjumlahkan data, sedangkan HLOOKUP mengurangi data", correct: false }
                ],
                pembahasan: "V pada VLOOKUP berarti Vertical (tegak) dan H pada HLOOKUP berarti Horizontal (mendatar)."
            },
            {
                id: 31,
                kategori: "Pengolahan Data",
                soal: "Apabila kita ingin menyalin hanya nilai akhir hasil perhitungan rumus ke sel lain tanpa membawa formulanya, perintah yang tepat adalah...",
                options: [
                    { text: "Paste Values", correct: true },
                    { text: "Paste Formatting", correct: false },
                    { text: "Paste Link", correct: false },
                    { text: "Format Painter", correct: false }
                ],
                pembahasan: "Paste Values menyalin angka/teks hasil akhir saja sehingga tidak akan berubah atau error jika sel sumber dihapus."
            },
            {
                id: 32,
                kategori: "Format & Tata Letak",
                soal: "Fitur 'Conditional Formatting' pada Excel berfungsi untuk...",
                options: [
                    { text: "Memberikan warna atau ikon sel secara otomatis berdasarkan aturan nilai tertentu (misal nilai < 75 berwarna merah)", correct: true },
                    { text: "Mengubah seluruh huruf kecil menjadi huruf kapital", correct: false },
                    { text: "Menghapus baris data yang ganda secara otomatis", correct: false },
                    { text: "Mengatur ukuran kertas sebelum dicetak", correct: false }
                ],
                pembahasan: "Conditional Formatting menerapkan pemformatan visual dinamis yang otomatis menyesuaikan kondisi nilai di dalam sel."
            }
        ];

        // =================================================================
        // 4. MANAJEMEN PENYIMPANAN PROGRES (LOCALSTORAGE)
        // =================================================================
        const STORAGE_KEY = "ruang_belajar_informatika_excel_v1";

        let appState = {
            studentName: "",
            completedModules: [],
            history: [],
            wrongQuestionIds: []
        };

        function loadState() {
            try {
                const saved = localStorage.getItem(STORAGE_KEY);
                if (saved) {
                    const parsed = JSON.parse(saved);
                    appState = { ...appState, ...parsed };
                }
            } catch (e) {
                console.warn("LocalStorage tidak tersedia:", e);
            }
            if (appState.studentName) {
                document.getElementById('studentName').value = appState.studentName;
            }
        }

        function saveState() {
            try {
                localStorage.setItem(STORAGE_KEY, JSON.stringify(appState));
            } catch (e) {
                console.warn("Gagal menyimpan progres:", e);
            }
            updateAllProgressUI();
        }

        function showToast(msg) {
            const toast = document.getElementById('toast');
            document.getElementById('toastText').textContent = msg;
            toast.classList.remove('translate-y-20', 'opacity-0');
            setTimeout(() => {
                toast.classList.add('translate-y-20', 'opacity-0');
            }, 2800);
        }

        // =================================================================
        // 5. RENDER MATERI & CONTOH BERTAHAP
        // =================================================================
        function renderMateri() {
            const container = document.getElementById('materiContainer');
            container.innerHTML = "";

            materiData.forEach((bab, idx) => {
                const isDone = appState.completedModules.includes(bab.id);
                const card = document.createElement('div');
                card.className = `bg-white rounded-2xl border transition-all ${isDone ? 'border-emerald-300 shadow-xs' : 'border-slate-200 shadow-sm'}`;
                card.innerHTML = `
                    <div class="p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 cursor-pointer select-none" onclick="toggleBab('${bab.id}')">
                        <div class="flex items-start gap-3.5">
                            <div class="w-9 h-9 rounded-xl flex items-center justify-center font-bold text-sm shrink-0 ${isDone ? 'bg-emerald-600 text-white' : 'bg-emerald-50 text-emerald-800 border border-emerald-200'}">
                                ${isDone ? '<i class="fa-solid fa-check"></i>' : idx + 1}
                            </div>
                            <div>
                                <h3 class="font-bold text-slate-900 text-base">${bab.judul}</h3>
                                <p class="text-xs text-slate-500 mt-0.5">${bab.ringkasan}</p>
                            </div>
                        </div>
                        <div class="flex items-center gap-2 self-end sm:self-center">
                            <span class="text-xs font-bold px-2.5 py-1 rounded-full ${isDone ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-600'}">
                                ${isDone ? 'Selesai Dibaca' : 'Belum Selesai'}
                            </span>
                            <i id="icon-${bab.id}" class="fa-solid fa-chevron-down text-slate-400 transition-transform ${idx === 0 ? 'rotate-180' : ''}"></i>
                        </div>
                    </div>
                    <div id="body-${bab.id}" class="${idx === 0 ? '' : 'hidden'} px-5 pb-5 pt-2 border-t border-slate-100 text-sm text-slate-700 leading-relaxed">
                        ${bab.konten}
                        <div class="mt-5 pt-3 border-t border-slate-100 flex justify-end">
                            <button type="button" onclick="toggleCompleteBab('${bab.id}')" class="px-4 py-2 rounded-xl text-xs font-bold transition flex items-center gap-2 cursor-pointer ${isDone ? 'bg-slate-100 text-slate-700 hover:bg-slate-200' : 'bg-emerald-700 text-white hover:bg-emerald-800'}">
                                <i class="fa-solid ${isDone ? 'fa-rotate-left' : 'fa-circle-check'}"></i>
                                <span>${isDone ? 'Tandai Belum Selesai' : 'Tandai Bab Ini Selesai'}</span>
                            </button>
                        </div>
                    </div>
                `;
                container.appendChild(card);
            });
        }

        function toggleBab(id) {
            const body = document.getElementById(`body-${id}`);
            const icon = document.getElementById(`icon-${id}`);
            body.classList.toggle('hidden');
            icon.classList.toggle('rotate-180');
        }

        function toggleCompleteBab(id) {
            if (appState.completedModules.includes(id)) {
                appState.completedModules = appState.completedModules.filter(item => item !== id);
                showToast("Status bab diperbarui.");
            } else {
                appState.completedModules.push(id);
                showToast("Hebat! Progres belajar bab tersimpan.");
            }
            saveState();
            renderMateri();
        }

        function renderContohSoal() {
            const container = document.getElementById('contohContainer');
            container.innerHTML = "";

            contohSoalData.forEach(item => {
                const stepsHTML = item.langkah.map((step, i) => `
                    <div class="flex items-start gap-3 p-3.5 rounded-xl bg-emerald-50/70 border border-emerald-100">
                        <span class="w-6 h-6 rounded-full bg-emerald-700 text-white text-xs font-bold flex items-center justify-center shrink-0 mt-0.5">${i + 1}</span>
                        <div class="text-xs sm:text-sm text-slate-800 leading-relaxed">${step}</div>
                    </div>
                `).join("");

                const card = document.createElement('div');
                card.className = "bg-white rounded-2xl p-6 shadow-sm border border-slate-200";
                card.innerHTML = `
                    <div class="inline-block px-3 py-1 rounded-full bg-amber-100 text-amber-900 text-xs font-bold mb-2">
                        ${item.topik}
                    </div>
                    <div class="text-sm sm:text-base font-semibold text-slate-900 mb-2">${item.pertanyaan}</div>
                    ${item.tabelHTML}
                    <div class="mt-4">
                        <button type="button" onclick="toggleLangkah(${item.nomor})" class="px-4 py-2 bg-slate-800 hover:bg-slate-900 text-white text-xs font-bold rounded-xl transition flex items-center gap-2 cursor-pointer">
                            <i class="fa-solid fa-stairs"></i>
                            <span id="btnLangkahText-${item.nomor}">Sembunyikan Langkah Penyelesaian</span>
                        </button>
                        <div id="langkahBox-${item.nomor}" class="mt-3 space-y-2.5">
                            ${stepsHTML}
                        </div>
                    </div>
                `;
                container.appendChild(card);
            });
        }

        function toggleLangkah(nomor) {
            const box = document.getElementById(`langkahBox-${nomor}`);
            const btnText = document.getElementById(`btnLangkahText-${nomor}`);
            box.classList.toggle('hidden');
            btnText.textContent = box.classList.contains('hidden') ? "Tampilkan Langkah Penyelesaian" : "Sembunyikan Langkah Penyelesaian";
        }

        // =================================================================
        // 6. ENGINE KUIS: PENGACAKAN SOAL & OPSI, KOREKSI, & REVIEW
        // =================================================================
        let currentSession = {
            mode: 'normal', // 'normal' atau 'wrong'
            questions: [],
            userAnswers: {}, // { index: optionIndex }
            currentIndex: 0
        };

        function shuffleArray(arr) {
            const copy = [...arr];
            for (let i = copy.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [copy[i], copy[j]] = [copy[j], copy[i]];
            }
            return copy;
        }

        function startQuiz(mode) {
            const nameInput = document.getElementById('studentName').value.trim();
            if (nameInput) {
                appState.studentName = nameInput;
                saveState();
            }

            let sourcePool = [];
            if (mode === 'wrong') {
                sourcePool = bankSoal.filter(q => appState.wrongQuestionIds.includes(q.id));
                if (sourcePool.length === 0) {
                    showToast("Tidak ada soal salah untuk diulang!");
                    return;
                }
            } else {
                const selectedRadio = document.querySelector('input[name="quizCount"]:checked');
                const count = selectedRadio ? parseInt(selectedRadio.value) : 20;
                sourcePool = shuffleArray(bankSoal).slice(0, count);
            }

            // Acak urutan soal DAN acak urutan pilihan jawaban (A, B, C, D) di setiap soal
            const preparedQuestions = shuffleArray(sourcePool).map(q => {
                const shuffledOptions = shuffleArray(q.options);
                return {
                    ...q,
                    shuffledOptions
                };
            });

            currentSession = {
                mode,
                questions: preparedQuestions,
                userAnswers: {},
                currentIndex: 0
            };

            document.getElementById('quizSetup').classList.add('hidden');
            document.getElementById('quizResult').classList.add('hidden');
            document.getElementById('quizActive').classList.remove('hidden');

            document.getElementById('quizModeBadge').textContent = mode === 'wrong' 
                ? `Mode Perbaikan (${preparedQuestions.length} Soal Salah)` 
                : `Evaluasi Mandiri (${preparedQuestions.length} Soal)`;

            renderQuestionNav();
            renderActiveQuestion();
        }

        function renderQuestionNav() {
            const grid = document.getElementById('questionNavGrid');
            grid.innerHTML = "";
            const total = currentSession.questions.length;
            let answeredCount = 0;

            currentSession.questions.forEach((_, idx) => {
                const isAnswered = currentSession.userAnswers[idx] !== undefined;
                if (isAnswered) answeredCount++;
                const isCurrent = idx === currentSession.currentIndex;

                const btn = document.createElement('button');
                btn.type = "button";
                btn.textContent = idx + 1;
                btn.onclick = () => {
                    currentSession.currentIndex = idx;
                    renderQuestionNav();
                    renderActiveQuestion();
                };

                let cls = "w-8 h-8 rounded-lg text-xs font-bold transition cursor-pointer border ";
                if (isCurrent) {
                    cls += "ring-2 ring-emerald-500 border-emerald-700 bg-emerald-700 text-white";
                } else if (isAnswered) {
                    cls += "bg-emerald-100 border-emerald-300 text-emerald-900";
                } else {
                    cls += "bg-slate-50 border-slate-200 text-slate-600 hover:bg-slate-100";
                }
                btn.className = cls;
                grid.appendChild(btn);
            });

            document.getElementById('quizAnsweredCount').textContent = `Terjawab: ${answeredCount} / ${total}`;
        }

        function renderActiveQuestion() {
            const idx = currentSession.currentIndex;
            const total = currentSession.questions.length;
            const q = currentSession.questions[idx];
            const letters = ["A", "B", "C", "D"];

            document.getElementById('quizQuestionCounter').textContent = `Soal ${idx + 1} dari ${total}`;
            document.getElementById('activeQCategory').textContent = q.kategori;
            document.getElementById('activeQNumber').textContent = `Nomor #${idx + 1}`;
            document.getElementById('activeQText').textContent = q.soal;

            const optionsBox = document.getElementById('activeQOptions');
            optionsBox.innerHTML = "";

            q.shuffledOptions.forEach((opt, optIdx) => {
                const isSelected = currentSession.userAnswers[idx] === optIdx;
                const btn = document.createElement('button');
                btn.type = "button";
                btn.onclick = () => selectAnswer(optIdx);
                btn.className = `w-full text-left p-4 rounded-xl border-2 transition flex items-start gap-3.5 cursor-pointer ${
                    isSelected 
                        ? 'border-emerald-600 bg-emerald-50/80 shadow-xs' 
                        : 'border-slate-200 bg-white hover:border-emerald-300 hover:bg-slate-50'
                }`;
                btn.innerHTML = `
                    <span class="w-7 h-7 rounded-lg flex items-center justify-center text-xs font-extrabold shrink-0 ${
                        isSelected ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-700'
                    }">${letters[optIdx]}</span>
                    <span class="text-sm font-medium text-slate-800 pt-0.5">${opt.text}</span>
                `;
                optionsBox.appendChild(btn);
            });

            document.getElementById('btnPrevQ').disabled = idx === 0;
            document.getElementById('btnPrevQ').classList.toggle('opacity-40', idx === 0);

            const btnNext = document.getElementById('btnNextQ');
            if (idx === total - 1) {
                btnNext.innerHTML = `<span>Selesai & Koreksi</span><i class="fa-solid fa-check"></i>`;
                btnNext.onclick = confirmSubmitQuiz;
            } else {
                btnNext.innerHTML = `<span>Selanjutnya</span><i class="fa-solid fa-chevron-right"></i>`;
                btnNext.onclick = nextQuestion;
            }
        }

        function selectAnswer(optIdx) {
            currentSession.userAnswers[currentSession.currentIndex] = optIdx;
            renderQuestionNav();
            renderActiveQuestion();
        }

        function prevQuestion() {
            if (currentSession.currentIndex > 0) {
                currentSession.currentIndex--;
                renderQuestionNav();
                renderActiveQuestion();
            }
        }

        function nextQuestion() {
            if (currentSession.currentIndex < currentSession.questions.length - 1) {
                currentSession.currentIndex++;
                renderQuestionNav();
                renderActiveQuestion();
            }
        }

        function confirmSubmitQuiz() {
            const total = currentSession.questions.length;
            const answered = Object.keys(currentSession.userAnswers).length;
            const unanswered = total - answered;

            const desc = document.getElementById('submitModalDesc');
            if (unanswered > 0) {
                desc.innerHTML = `Masih ada <strong class="text-rose-600">${unanswered} soal</strong> yang belum kamu jawab (otomatis dianggap salah jika dikumpulkan). Yakin ingin mengoreksi sekarang?`;
            } else {
                desc.textContent = `Semua ${total} soal telah terjawab! Klik "Ya, Koreksi Nilai" untuk melihat skor dan pembahasan lengkap.`;
            }

            const modal = document.getElementById('submitModal');
            modal.classList.remove('hidden');
            modal.classList.add('flex');
        }

        function closeSubmitModal() {
            const modal = document.getElementById('submitModal');
            modal.classList.add('hidden');
            modal.classList.remove('flex');
        }

        function finishQuiz() {
            closeSubmitModal();
            const total = currentSession.questions.length;
            let correctCount = 0;
            const sessionWrongIds = [];
            const sessionCorrectIds = [];

            currentSession.questions.forEach((q, idx) => {
                const chosenIdx = currentSession.userAnswers[idx];
                const isCorrect = chosenIdx !== undefined && q.shuffledOptions[chosenIdx].correct === true;
                if (isCorrect) {
                    correctCount++;
                    sessionCorrectIds.push(q.id);
                } else {
                    sessionWrongIds.push(q.id);
                }
            });

            const wrongCount = total - correctCount;
            const score = Math.round((correctCount / total) * 100);

            // Perbarui daftar soal salah di penyimpanan perangkat
            // Hapus soal yang sudah berhasil dijawab benar, tambahkan yang masih salah
            let updatedWrong = appState.wrongQuestionIds.filter(id => !sessionCorrectIds.includes(id));
            sessionWrongIds.forEach(id => {
                if (!updatedWrong.includes(id)) updatedWrong.push(id);
            });
            appState.wrongQuestionIds = updatedWrong;

            // Simpan riwayat sesi
            const now = new Date();
            const timeStr = now.toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' }) + 
                            " " + now.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });

            appState.history.unshift({
                time: timeStr,
                name: appState.studentName || "Siswa Kelas VIII",
                mode: currentSession.mode === 'wrong' ? `Perbaikan (${total} Soal)` : `Evaluasi (${total} Soal)`,
                correct: correctCount,
                wrong: wrongCount,
                total,
                score
            });

            saveState();

            // Tampilkan layar hasil
            document.getElementById('quizActive').classList.add('hidden');
            document.getElementById('quizResult').classList.remove('hidden');

            document.getElementById('resultStudentInfo').textContent = `Peserta: ${appState.studentName || "Siswa Kelas VIII"} • ${currentSession.mode === 'wrong' ? 'Mode Perbaikan Soal Salah' : 'Sesi Evaluasi Mandiri'}`;
            document.getElementById('finalScoreDisplay').textContent = score;
            document.getElementById('resCorrectCount').textContent = correctCount;
            document.getElementById('resWrongCount').textContent = wrongCount;
            document.getElementById('resTotalCount').textContent = total;

            const predEl = document.getElementById('finalPredicate');
            const scoreEl = document.getElementById('finalScoreDisplay');
            if (score >= 85) {
                predEl.textContent = "Sangat Baik (Melampaui KKTP)";
                predEl.className = "text-xs font-bold mt-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 inline-block";
                scoreEl.className = "text-5xl font-black text-emerald-700 mt-1";
            } else if (score >= 75) {
                predEl.textContent = "Baik (Tuntas KKTP)";
                predEl.className = "text-xs font-bold mt-2 px-3 py-1 rounded-full bg-blue-100 text-blue-800 inline-block";
                scoreEl.className = "text-5xl font-black text-blue-700 mt-1";
            } else {
                predEl.textContent = "Perlu Latihan Ulang (Belum Tuntas)";
                predEl.className = "text-xs font-bold mt-2 px-3 py-1 rounded-full bg-amber-100 text-amber-800 inline-block";
                scoreEl.className = "text-5xl font-black text-amber-600 mt-1";
            }

            const btnRetry = document.getElementById('btnRetryWrongResult');
            if (appState.wrongQuestionIds.length > 0) {
                btnRetry.classList.remove('hidden');
            } else {
                btnRetry.classList.add('hidden');
            }

            renderReviewList('all');
            window.scrollTo({ top: 0, behavior: 'smooth' });
        }

        function renderReviewList(filter) {
            const container = document.getElementById('reviewContainer');
            container.innerHTML = "";
            const letters = ["A", "B", "C", "D"];

            currentSession.questions.forEach((q, idx) => {
                const chosenIdx = currentSession.userAnswers[idx];
                const isCorrect = chosenIdx !== undefined && q.shuffledOptions[chosenIdx].correct === true;

                if (filter === 'wrong' && isCorrect) return;

                const correctOptIdx = q.shuffledOptions.findIndex(o => o.correct);
                const userAnswerText = chosenIdx !== undefined 
                    ? `${letters[chosenIdx]}. ${q.shuffledOptions[chosenIdx].text}` 
                    : "Tidak Dijawab";
                const correctAnswerText = `${letters[correctOptIdx]}. ${q.shuffledOptions[correctOptIdx].text}`;

                const item = document.createElement('div');
                item.className = `p-4 sm:p-5 rounded-xl border ${isCorrect ? 'border-emerald-200 bg-emerald-50/30' : 'border-rose-200 bg-rose-50/30'}`;
                item.innerHTML = `
                    <div class="flex items-center justify-between gap-2 mb-2">
                        <span class="text-xs font-bold text-slate-500">Soal #${idx + 1} • ${q.kategori}</span>
                        <span class="text-xs font-bold px-2.5 py-0.5 rounded-full ${isCorrect ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800'}">
                            ${isCorrect ? '<i class="fa-solid fa-check mr-1"></i>Benar' : '<i class="fa-solid fa-xmark mr-1"></i>Salah'}
                        </span>
                    </div>
                    <p class="text-sm font-semibold text-slate-900 mb-3">${q.soal}</p>
                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs mb-3">
                        <div class="p-2.5 rounded-lg ${isCorrect ? 'bg-emerald-100/70 text-emerald-950' : 'bg-rose-100/70 text-rose-950'}">
                            <strong>Jawaban Kamu:</strong><br>${userAnswerText}
                        </div>
                        <div class="p-2.5 rounded-lg bg-blue-50 text-blue-950 border border-blue-100">
                            <strong>Kunci Jawaban:</strong><br>${correctAnswerText}
                        </div>
                    </div>
                    <div class="p-3 rounded-lg bg-white border border-slate-200 text-xs text-slate-700 leading-relaxed">
                        <strong class="text-slate-900"><i class="fa-solid fa-lightbulb text-amber-500 mr-1"></i>Pembahasan:</strong> ${q.pembahasan}
                    </div>
                `;
                container.appendChild(item);
            });
        }

        function filterReview(type) {
            renderReviewList(type);
        }

        function resetToSetup() {
            document.getElementById('quizResult').classList.add('hidden');
            document.getElementById('quizActive').classList.add('hidden');
            document.getElementById('quizSetup').classList.remove('hidden');
            updateAllProgressUI();
        }

        // =================================================================
        // 7. NAVIGASI TAB & UPDATE STATISTIK PROGRES PERANGKAT
        // =================================================================
        function switchTab(tabName) {
            document.querySelectorAll('.tab-content').forEach(el => el.classList.add('hidden'));
            document.getElementById(`tab-${tabName}`).classList.remove('hidden');

            document.querySelectorAll('.nav-btn').forEach(btn => {
                btn.classList.remove('tab-active');
                btn.classList.add('text-emerald-100', 'hover:bg-white/10');
            });
            const activeBtn = document.getElementById(`nav-${tabName}`);
            activeBtn.classList.add('tab-active');
            activeBtn.classList.remove('text-emerald-100', 'hover:bg-white/10');

            updateAllProgressUI();
            window.scrollTo({ top: 0, behavior: 'smooth' });
        }

        function updateAllProgressUI() {
            // Progres Modul
            const doneCount = appState.completedModules.length;
            const totalMod = materiData.length;
            const pct = Math.round((doneCount / totalMod) * 100);
            document.getElementById('modulProgressText').textContent = `${doneCount} / ${totalMod} Bab Selesai`;
            document.getElementById('modulProgressBar').style.width = `${pct}%`;

            // Kotak Ulangi Soal Salah di Setup Kuis
            const wrongCount = appState.wrongQuestionIds.length;
            const retryBox = document.getElementById('retryWrongBox');
            if (wrongCount > 0) {
                retryBox.classList.remove('hidden');
                document.getElementById('retryWrongDesc').textContent = `Kamu memiliki ${wrongCount} soal yang perlu diperbaiki.`;
            } else {
                retryBox.classList.add('hidden');
            }

            // Tab Progres Saya
            document.getElementById('statMateriDone').textContent = `${doneCount} / ${totalMod} Bab`;
            document.getElementById('statTotalSessions').textContent = `${appState.history.length} Kali`;
            document.getElementById('statWrongBankCount').textContent = `${wrongCount} Soal`;

            if (appState.history.length > 0) {
                const maxScore = Math.max(...appState.history.map(h => h.score));
                document.getElementById('statHighestScore').textContent = maxScore;
            } else {
                document.getElementById('statHighestScore').textContent = "-";
            }

            // Render Tabel Riwayat
            const tbody = document.getElementById('historyTableBody');
            tbody.innerHTML = "";
            if (appState.history.length === 0) {
                tbody.innerHTML = `<tr><td colspan="5" class="py-6 text-center text-slate-400">Belum ada riwayat evaluasi. Silakan kerjakan soal pada tab Evaluasi!</td></tr>`;
            } else {
                appState.history.forEach(h => {
                    const tr = document.createElement('tr');
                    tr.innerHTML = `
                        <td class="py-3 px-4 text-slate-600">${h.time}</td>
                        <td class="py-3 px-4 font-semibold text-slate-800">${h.name}</td>
                        <td class="py-3 px-4 text-slate-600">${h.mode}</td>
                        <td class="py-3 px-4 text-center">
                            <span class="text-emerald-700 font-bold">${h.correct}</span> / <span class="text-rose-600 font-bold">${h.wrong}</span>
                        </td>
                        <td class="py-3 px-4 text-center">
                            <span class="px-2.5 py-1 rounded-full text-xs font-extrabold ${h.score >= 75 ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800'}">${h.score}</span>
                        </td>
                    `;
                    tbody.appendChild(tr);
                });
            }
        }

        function openResetProgressModal() {
            const modal = document.getElementById('resetModal');
            modal.classList.remove('hidden');
            modal.classList.add('flex');
        }

        function closeResetModal() {
            const modal = document.getElementById('resetModal');
            modal.classList.add('hidden');
            modal.classList.remove('flex');
        }

        function confirmResetProgress() {
            localStorage.removeItem(STORAGE_KEY);
            appState = {
                studentName: "",
                completedModules: [],
                history: [],
                wrongQuestionIds: []
            };
            document.getElementById('studentName').value = "";
            closeResetModal();
            renderMateri();
            updateAllProgressUI();
            showToast("Semua progres belajar di perangkat telah direset.");
        }

        // =================================================================
        // 8. INISIALISASI APLIKASI SAAT HALAMAN DIMUAT
        // =================================================================
        window.addEventListener('DOMContentLoaded', () => {
            loadState();
            renderMateri();
            renderContohSoal();
            updateAllProgressUI();
        });
    </script>
</body>
</html>

# Prompt Git Harian

Berikut adalah kumpulan perintah (command) Git harian yang paling sering digunakan dalam pengembangan perangkat lunak, dikelompokkan berdasarkan alur kerjanya:

1. Memulai & Mengambil Kode (Setup & Sync)

• git clone <url-repo> — Mengunduh salinan repositori dari server (seperti GitHub/GitLab) ke komputer lokal.
• git pull — Mengambil perubahan terbaru dari remote repository dan langsung menggabungkannya (merge) ke branch yang sedang aktif.
• git fetch — Mengambil informasi perubahan terbaru dari remote tanpa langsung menggabungkannya ke kode lokal (aman untuk mengecek update terlebih dahulu).

2. Mengecek Status & Riwayat (Inspection)

• git status — Melihat daftar file yang diubah, ditambahkan, atau siap di-commit (perintah yang paling sering diketik).
• git diff — Melihat detail baris kode yang berubah sebelum masuk ke staging area.
• git log --oneline — Melihat riwayat commit secara ringkas dalam satu baris per commit.

3. Menyimpan Perubahan (Staging & Committing)

• git add . — Menambahkan semua perubahan file ke staging area untuk persiapan commit. (Gunakan git add <nama-file> jika hanya ingin memilih file tertentu).
• git commit -m "pesan commit" — Menyimpan perubahan yang ada di staging area ke riwayat lokal beserta pesan penjelasannya.
• git commit --amend — Memperbaiki pesan commit terakhir atau menambahkan file yang kelupaan ke commit terakhir.

4. Mengelola Cabang (Branching)

• git branch — Melihat daftar semua branch lokal dan menandai branch mana yang sedang aktif.
• git checkout -b <nama-branch> atau git switch -c <nama-branch> — Membuat branch baru sekaligus langsung berpindah ke branch tersebut.
• git checkout <nama-branch> atau git switch <nama-branch> — Berpindah ke branch lain yang sudah ada.
• git merge <nama-branch> — Menggabungkan perubahan dari branch lain ke branch yang sedang aktif saat ini.

5. Mengirim Perubahan (Pushing)

• git push — Mengunggah commit lokal ke remote repository.
• git push -u origin <nama-branch> — Mengunggah branch lokal baru ke remote untuk pertama kalinya.

6. Menyimpan Sementara & Membatalkan (Stash & Undo)

• git stash — Menyimpan sementara perubahan yang belum siap di-commit agar direktori kerja kembali bersih (berguna saat harus pindah branch mendadak).
• git stash pop — Mengembalikan perubahan yang sebelumnya disimpan dengan git stash.
• git restore <nama-file> — Membatalkan perubahan pada suatu file dan mengembalikannya seperti kondisi commit terakhir.
• git reset --soft HEAD~1 — Membatalkan commit terakhir, tetapi tetap menyimpan perubahan kodenya di staging area.

Contoh Alur Kerja Harian (Daily Workflow)

1. Pastikan kode terbaru: git pull
2. Buat branch untuk fitur/perbaikan baru: git switch -c feat/login-page
3. Kerjakan kode, lalu cek perubahan: git status
4. Simpan perubahan: git add . lalu git commit -m "feat: add login validation"
5. Kirim ke server: git push -u origin feat/login-page
Apakah Anda membutuhkan penjelasan lebih lanjut tentang:
• Cara mengatasi merge conflict
• Strategi Git branching (seperti Git Flow atau Trunk-Based)
• Penggunaan git rebase vs git merge
Beri tahu saya agar bisa saya berikan contoh kasusnya.

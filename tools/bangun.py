"""Membuat isi www/ dari kode Apps Script asli di folder sumber/.

Jalankan: python3 tools/bangun.py
- www/gas/kode.js   : gabungan Code.gs + investasi.gs + BudgetRinci.gs (sudah disesuaikan)
- www/form.html, www/dashboard.html, www/investasi.html : halaman asli + Tema + jembatan google.script.run

Kode di sumber/ adalah salinan dari project Apps Script pribadi (tidak diubah).
Penyesuaian untuk versi jual dilakukan di sini, bukan di file sumber.
"""
import os
import re

AKAR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SUMBER = os.path.join(AKAR, 'sumber')
WWW = os.path.join(AKAR, 'www')


def baca(nama):
    with open(os.path.join(SUMBER, nama), encoding='utf-8') as f:
        return f.read()


def tulis(path, isi):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        f.write(isi)


def ganti(teks, lama, baru, minimal=1, nama=''):
    n = teks.count(lama)
    if n < minimal:
        raise SystemExit('Pola tidak ditemukan di %s: %r' % (nama, lama[:80]))
    return teks.replace(lama, baru)


def umum(teks):
    # Nama pemegang dompet dibuat umum.
    teks = teks.replace('Baba', 'Orang 1').replace('Bubu', 'Orang 2')
    return teks


# ---------------- kode server ----------------
code = umum(baca('Code.gs'))
# Budget awal: kosong (diisi sendiri oleh pengguna).
m = re.search(r'const BUDGET_SARAN_AWAL = \{(.*?)\n\};', code, re.S)
if not m:
    raise SystemExit('BUDGET_SARAN_AWAL tidak ditemukan')
isi_budget = re.sub(r":\s*\d+", ': 0', m.group(1))
code = code[:m.start(1)] + isi_budget + code[m.end(1):]
code = ganti(code,
             "throw new Error('API Key AI belum di-setup. Buka menu Keuangan > Setup API Key AI (Mistral - Gratis).');",
             "throw new Error('Fitur baca nota dengan AI belum aktif untuk akun ini. Hubungi penjual lewat WhatsApp untuk mengaktifkan, atau isi transaksi secara manual.');",
             nama='Code.gs')
# Model AI gratis OpenRouter tidak dipakai di versi jual (nota pembeli bisa dipakai untuk melatih model).
code = ganti(code, "  if (kunciOpenRouter) {\n    percobaan.push({ nama: 'OpenRouter gratis'",
             "  if (false) {\n    percobaan.push({ nama: 'OpenRouter gratis'", nama='Code.gs')
code = ganti(code, "'Foto Bukti Keuangan - ' + ss.getName()", "'Foto Nota - Catatan Keuangan'", nama='Code.gs')

investasi = umum(baca('investasi.gs'))
budget = umum(baca('BudgetRinci.gs'))

kode = ('/* Dibuat otomatis oleh tools/bangun.py dari sumber/*.gs. Jangan diedit langsung. */\n'
        + code + '\n\n// ===== investasi.gs =====\n' + investasi
        + '\n\n// ===== BudgetRinci.gs =====\n' + budget + '\n'
        # Di Apps Script variabel cache kosong lagi setiap kali jalan; di aplikasi mesin hidup terus,
        # jadi dikosongkan sebelum tiap fungsi (dipanggil runtime.js).
        + '\nfunction awalJalan_() { CACHE_UNTUK_ = null; CACHE_PERIODE_ = null; }\n')
tulis(os.path.join(WWW, 'gas', 'kode.js'), kode)

# ---------------- halaman ----------------
tema = baca('Tema.html')
SISIPAN_KLIEN = '<script src="gas/client.js"></script>\n'

halaman = {
    'Form.html': 'form.html',
    'Dashboard.html': 'dashboard.html',
    'DashboardInvestasi.html': 'investasi.html',
}
for asal, tujuan in halaman.items():
    h = umum(baca(asal))
    h = re.sub(r"<\?!=\s*include\(\s*'Tema'\s*\);?\s*\?>", lambda _m: tema, h)
    if '<?' in h:
        raise SystemExit('Masih ada scriptlet Apps Script di ' + asal)
    if h.count('</head>') != 1:
        raise SystemExit('</head> tidak tunggal di ' + asal)
    h = h.replace('</head>', SISIPAN_KLIEN + '</head>', 1)
    if asal == 'Dashboard.html':
        # Foto nota privat di Drive pengguna: langsung pakai jalur getFotoNota (base64).
        h = ganti(h,
                  "if (fileId) img.src = 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(fileId) + '&sz=w1600';\n      else img.onerror();",
                  "img.onerror();", nama=asal)
    tulis(os.path.join(WWW, tujuan), '<!-- Dibuat otomatis oleh tools/bangun.py dari sumber/' + asal + ' -->\n' + h)

print('www/ siap:', ', '.join(['gas/kode.js'] + list(halaman.values())))

# Perbaikan 6: judul kegiatan bisa diedit, tambah/hapus kegiatan, kirim lewat WhatsApp.
$ErrorActionPreference = 'Stop'
if (-not (Test-Path 'laporan.html')) { "laporan.html tidak ditemukan. Jalankan dari folder admin-alam-raya."; return }
$path = (Resolve-Path 'laporan.html').Path
$isi = [System.IO.File]::ReadAllText($path)
if ($isi.Contains('function lbTambahKeg')) { "Sudah pernah diterapkan, file tidak diubah"; return }

$fn = @'
function lbTambahKeg() {
            LB.keg.push({ nama: 'Kegiatan Baru', desc: '', ket: 'Kegiatan dilakukan setiap kunjungan selama bulan {BULAN}\n\n', foto: [] });
            lbRender();
        }
        function lbHapusKeg(i) {
            if (!LB.keg[i]) return;
            if (!window.confirm('Hapus kegiatan "' + LB.keg[i].nama + '" dari laporan ini?')) return;
            LB.keg.splice(i, 1);
            lbRender();
        }
        function lbWaNormal(s) {
            var d = String(s || '').replace(/\D/g, '');
            if (!d) return '';
            if (d.indexOf('62') === 0) return d.length >= 10 ? d : '';
            if (d.charAt(0) === '0') d = '62' + d.slice(1);
            else if (d.charAt(0) === '8') d = '62' + d;
            return d.length >= 10 ? d : '';
        }
        function lbWaCari(cust) {
            var c = String(cust || '').trim().toLowerCase();
            if (!c) return Promise.resolve('');
            return db.collection('customers').get().then(function (s) {
                var hasil = '';
                s.forEach(function (d) {
                    if (hasil) return;
                    var x = d.data();
                    var n = String(x.nama || x.name || x.nama_pelanggan || x.namaPelanggan || x.nama_customer || x.customer || '').trim().toLowerCase();
                    if (n && n === c) hasil = String(x.telepon || x.Telepon || x.no_telepon || x.noTelepon || x.no_hp || x.noHp || x.hp || x.phone || x.whatsapp || x.wa || x.no_wa || x.nomor || '');
                });
                return hasil;
            }).catch(function () { return ''; });
        }
        function lbWaIsi() {
            var el = document.getElementById('lbWaNo'), hint = document.getElementById('lbWaHint');
            if (!el) return Promise.resolve('');
            return lbWaCari(document.getElementById('lbCustomer').value).then(function (n) {
                el.value = n || '';
                if (hint) hint.textContent = n ? 'Diambil dari Data Pelanggan. Boleh diubah.' : 'Nomor tidak ditemukan di Data Pelanggan. Isi manual.';
                return n;
            });
        }
        function lbWaInit() {
            if (document.getElementById('lbWa')) return;
            var btn = document.querySelector('[onclick="lbSimpan()"]');
            if (!btn) return;
            var box = document.createElement('div');
            box.id = 'lbWa';
            box.className = 'mt-3 border border-emerald-200 rounded-2xl bg-emerald-50 p-3 space-y-2';
            box.innerHTML = '<div class="text-[11px] font-bold uppercase text-emerald-800"><i class="fab fa-whatsapp"></i> Kirim ke Customer lewat WhatsApp</div>' +
                '<div class="grid grid-cols-1 md:grid-cols-3 gap-2 items-end">' +
                '<div><label class="block text-[11px] font-bold text-slate-700 uppercase mb-1">Nomor WhatsApp</label><input type="text" id="lbWaNo" placeholder="mis. 081234567890" class="w-full px-3.5 py-2.5 rounded-xl input-3d text-xs font-semibold bg-white outline-none text-slate-700"><div id="lbWaHint" class="text-[10px] text-slate-500 mt-1"></div></div>' +
                '<div class="md:col-span-2"><label class="block text-[11px] font-bold text-slate-700 uppercase mb-1">Pesan</label><textarea id="lbWaPesan" rows="4" class="w-full px-3 py-2 rounded-xl input-3d text-xs bg-white outline-none text-slate-700"></textarea></div></div>' +
                '<button type="button" onclick="lbKirimWa()" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-4 py-2.5 rounded-xl text-xs btn-3d cursor-pointer"><i class="fab fa-whatsapp"></i> Buat PDF &amp; Buka WhatsApp</button>' +
                '<div class="text-[10px] text-slate-500">WhatsApp tidak bisa menerima file otomatis dari web. PDF akan terunduh, lalu WhatsApp terbuka ke nomor customer. Lampirkan PDF-nya (ikon klip) dan kirim.</div>';
            btn.parentElement.insertAdjacentElement('afterend', box);
            document.getElementById('lbWaPesan').value = 'Yth. Bapak/Ibu {CUSTOMER},\n\nBerikut kami kirimkan Laporan Maintenance STP bulan {BULAN} dari CV. Alam Raya (file PDF terlampir).\n\nTerima kasih atas kepercayaannya.\n\nSalam,\nCV. Alam Raya';
            document.getElementById('lbCustomer').addEventListener('change', lbWaIsi);
            lbWaIsi();
        }
        function lbKirimWa() {
            var info = document.getElementById('lbInfo');
            var cust = document.getElementById('lbCustomer').value.trim(), m = document.getElementById('lbMonth').value;
            if (!cust || !m) { info.innerText = 'Isi customer dan bulan dulu (di bagian atas panel).'; return; }
            var w = window.open('about:blank', '_blank');
            info.innerText = 'Memproses foto, mohon tunggu...';
            var ambil = function (p) {
                try { return Promise.resolve(typeof loadLogoAsBase64 === 'function' ? loadLogoAsBase64(p) : '').catch(function () { return ''; }); }
                catch (e) { return Promise.resolve(''); }
            };
            var nama = 'Laporan_Maintenance_' + cust.replace(/[^A-Za-z0-9]+/g, '_') + '_' + m;
            var no = lbWaNormal(document.getElementById('lbWaNo').value);
            var pNo = no ? Promise.resolve(no) : lbWaIsi().then(function (n) { return lbWaNormal(n); });
            pNo.then(function (nomor) {
                if (!nomor) { if (w) w.close(); info.innerText = 'Gagal: nomor WhatsApp customer belum diisi atau tidak valid.'; return; }
                return Promise.all([lbMuatJsPdf(), lbSiapkanFotoAsli(), ambil('/images/logo.png'), ambil('/images/ttd.png')]).then(function (r) {
                    var map = r[1], logo = r[2] || '', ttd = r[3] || '';
                    return Promise.all([lbDim(logo), lbDim(ttd), lbSampulPng(LB.tema.utama, LB.tema.aksen)]).then(function (x) {
                        var doc = lbBuatPdf(map, logo, ttd, x[2], x[0], x[1]);
                        doc.save(nama + '.pdf');
                        var namaResmi = document.getElementById('lbNamaResmi').value.trim() || cust;
                        var teks = document.getElementById('lbWaPesan').value.replace(/\{CUSTOMER\}/g, namaResmi).replace(/\{BULAN\}/g, lbBulanNama());
                        var url = 'https://wa.me/' + nomor + '?text=' + encodeURIComponent(teks);
                        if (w) { w.location.href = url; } else { window.open(url, '_blank'); }
                        info.innerText = 'PDF selesai diunduh. WhatsApp dibuka: lampirkan file ' + nama + '.pdf dari folder Downloads, lalu kirim.';
                    });
                });
            }).catch(function (e) { if (w) { try { w.close(); } catch (x) {} } info.innerText = 'Gagal membuat PDF: ' + e.message; });
        }
        function lbHapusFoto(i, id) {
'@.TrimEnd()

$judulLama = @'
'<div class="font-bold text-sm text-slate-900">' + (i + 1) + '. ' + escapeHtml(k.nama) + '</div>' +
'@.Trim()
$judulBaru = @'
'<div class="flex items-center gap-2"><span class="font-bold text-sm text-slate-900">' + (i + 1) + '.</span><input type="text" value="' + escapeHtml(k.nama) + '" oninput="LB.keg[' + i + '].nama=this.value" class="flex-1 px-3 py-2 rounded-xl input-3d text-sm font-bold bg-white outline-none text-slate-900"><button type="button" onclick="lbHapusKeg(' + i + ')" title="Hapus kegiatan" class="bg-red-600 hover:bg-red-700 text-white font-bold px-3 py-2 rounded-xl text-xs cursor-pointer"><i class="fas fa-trash"></i></button></div>' +
'@.Trim()

$listLama = '<div id="lbKegList" class="space-y-3"></div>'
$listBaru = $listLama + '
                <div><button type="button" onclick="lbTambahKeg()" class="bg-teal-700 hover:bg-teal-800 text-white font-bold px-4 py-2.5 rounded-xl text-xs btn-3d cursor-pointer"><i class="fas fa-plus"></i> Tambah Kegiatan</button></div>'

$draftLama = 'LB.draftFoto = [];'
$draftBaru = 'LB.draftFoto = []; if ((x.keg || []).length) LB.keg.length = Math.min(LB.keg.length, x.keg.length); (x.keg || []).forEach(function (k, i) { if (!LB.keg[i]) LB.keg[i] = { nama: k.nama || ''Kegiatan'', desc: '''', ket: '''', foto: [] }; if (k.nama) LB.keg[i].nama = k.nama; });'

$initLama = 'lbStatusInit(); lbDaftarInit();'
$initBaru = 'lbStatusInit(); lbWaInit(); lbDaftarInit();'

$daftar = @(
  @('function lbHapusFoto(i, id) {', $fn),
  @($judulLama, $judulBaru),
  @($listLama, $listBaru),
  @($draftLama, $draftBaru),
  @($initLama, $initBaru)
)
$ok = $true
foreach ($p in $daftar) {
  $c = ([regex]::Matches($isi, [regex]::Escape($p[0]))).Count
  "Ditemukan $c x : " + $p[0].Substring(0, [Math]::Min(55, $p[0].Length))
  if ($c -ne 1) { $ok = $false }
}
if (-not $ok) { "Ada yang tidak ditemukan tepat 1x, file TIDAK diubah"; return }

$cad = Join-Path $env:USERPROFILE 'Desktop\laporan-cadangan-sebelum-terapkan6.html'
[System.IO.File]::WriteAllText($cad, $isi, (New-Object System.Text.UTF8Encoding($false)))
foreach ($p in $daftar) { $isi = $isi.Replace($p[0], $p[1]) }
[System.IO.File]::WriteAllText($path, $isi, (New-Object System.Text.UTF8Encoding($false)))
"Berhasil. Cadangan: $cad"

# Perbaikan 5: warna tulisan judul kolom (default hitam, bisa diubah).
$ErrorActionPreference = 'Stop'
if (-not (Test-Path 'laporan.html')) { "laporan.html tidak ditemukan. Jalankan dari folder admin-alam-raya."; return }
$path = (Resolve-Path 'laporan.html').Path
$isi = [System.IO.File]::ReadAllText($path)
if ($isi.Contains('function lbHeadSet')) { "Sudah pernah diterapkan, file tidak diubah"; return }

$fn = @'
function lbHeadSet(c) {
            LB.warnaHead = c;
            var he = document.getElementById('lbWarnaHead');
            if (he) he.value = c;
            var m = document.getElementById('lbMonth').value;
            try { if (m) localStorage.setItem('lb_head_' + m, c); } catch (e) {}
        }
        function lbHeadInput() { lbHeadSet(document.getElementById('lbWarnaHead').value); }
        function lbTemaSet(u, a) {
'@.TrimEnd()

$ui = @'
<label class="text-[11px] font-bold text-slate-700 uppercase">Warna Tulisan Judul Kolom</label><input type="color" id="lbWarnaHead" value="#000000" oninput="lbHeadInput()" class="w-10 h-9 rounded cursor-pointer"><button type="button" onclick="lbHeadSet('#000000')" class="text-[11px] font-bold text-slate-700 border border-slate-300 rounded-lg px-2 py-1 cursor-pointer">Hitam</button>
                        <span class="text-[11px] text-slate-500">Tema cepat:</span>
'@.TrimEnd()

$muat = @'
document.getElementById('lbWarna2').value = LB.tema.aksen;
            try { LB.warnaHead = localStorage.getItem('lb_head_' + m) || '#000000'; } catch (e) { LB.warnaHead = '#000000'; }
            var heEl = document.getElementById('lbWarnaHead'); if (heEl) heEl.value = LB.warnaHead;
'@.TrimEnd()

$pdfLama = "doc.text(lb[c], xs[c] + cw[c] / 2, y + 5.8, { align: 'center' });"
$pdfBaru = "doc.setTextColor.apply(doc, lbHex(LB.warnaHead || '#000000')); " + $pdfLama

# anchor, pengganti, jumlah yang diharapkan
$daftar = @(
  @('function lbTemaSet(u, a) {', $fn, 1),
  @('<span class="text-[11px] text-slate-500">Tema cepat:</span>', $ui, 1),
  @("document.getElementById('lbWarna2').value = LB.tema.aksen;", $muat, 1),
  @($pdfLama, $pdfBaru, 2),
  @("th{color:' + U + '}", "th{color:' + (LB.warnaHead || '#000000') + '}", 1)
)

$ok = $true
foreach ($p in $daftar) {
  $c = ([regex]::Matches($isi, [regex]::Escape($p[0]))).Count
  "Ditemukan $c x (harus $($p[2])) : " + $p[0].Substring(0, [Math]::Min(50, $p[0].Length))
  if ($c -ne $p[2]) { $ok = $false }
}
if (-not $ok) { "Ada yang tidak sesuai jumlahnya, file TIDAK diubah"; return }

$cad = Join-Path $env:USERPROFILE 'Desktop\laporan-cadangan-sebelum-terapkan5.html'
[System.IO.File]::WriteAllText($cad, $isi, (New-Object System.Text.UTF8Encoding($false)))
foreach ($p in $daftar) { $isi = $isi.Replace($p[0], $p[1]) }
[System.IO.File]::WriteAllText($path, $isi, (New-Object System.Text.UTF8Encoding($false)))
"Berhasil. Cadangan: $cad"

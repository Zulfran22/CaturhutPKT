/* ============================================================
   PAIRING ENGINE — Sistem Swiss
   Turnamen Catur HUT Kemerdekaan RI ke-81 · Chess Club PKT Bontang

   Cara pasang:
   1. Buka Google Sheet turnamen ini.
   2. Menu Extensions > Apps Script.
   3. Hapus isi default (Code.gs), tempel seluruh isi file ini.
   4. Simpan (ikon disket / Ctrl+S), kasih nama project bebas.
   5. Reload tab Google Sheet (refresh browser).
   6. Muncul menu baru "Turnamen" di sebelah Help. Klik
      Turnamen > Generate Babak Selanjutnya.
   7. Pertama kali jalan, Google minta izin akses ke Sheet ini
      ("izin belum diverifikasi" itu wajar untuk script pribadi) —
      pilih akun kamu > Advanced/Lanjutan > Buka (nama project) (unsafe) > Allow.

   Penting sebelum turnamen asli mulai:
   Kalau tab PAIRING masih ada data contoh/dummy dari template,
   KOSONGKAN dulu isinya (sisakan baris header saja). Kalau tidak,
   script akan mengira babak itu babak asli yang sudah berjalan.

   Aturan pairing:
   - Babak 1: peserta diacak, lalu dipasangkan berurutan (murni acak,
     wajar karena belum ada data kekuatan).
   - Babak 2 dst: dikelompokkan berdasar poin (Swiss), dipasangkan
     dengan lawan terdekat skor yang BELUM PERNAH ketemu. Kalau
     terpaksa kehabisan lawan baru, baru boleh rematch (akan
     diberi tahu lewat peringatan).
   - Ganjil peserta -> bye otomatis untuk peserta skor terendah yang
     belum pernah dapat bye (babak 1: dipilih acak).
   - Warna (putih/hitam) diseimbangkan: yang paling sedikit pegang
     putih dapat putih; kalau imbang, yang terakhir pegang hitam
     dapat putih giliran ini.
   - Sebelum generate, script cek: semua partai babak berjalan
     harus sudah ada Hasil-nya. Kalau belum, digagalkan dengan
     pesan partai mana yang belum selesai.
   ============================================================ */

const SHEETS = { config: "CONFIG", peserta: "PESERTA", pairing: "PAIRING" };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Turnamen")
    .addItem("Generate Babak Selanjutnya", "generateNextRound")
    .addToUi();
}

/* ───────── Utilitas (samakan persis dengan logic di web) ───────── */

function norm(s) { return String(s || "").trim().replace(/\s+/g, " "); }
function key(s) { return norm(s).toLowerCase(); }

const BYE_RE = /^(bye|-|—|kosong|libur)$/i;
function isBye(n) { return !n || BYE_RE.test(norm(n)); }

function parseHasil(raw) {
  const s = norm(raw).toLowerCase().replace(/\s/g, "");
  if (!s) return null;
  if (/^(½-½|0[.,]5-0[.,]5|1\/2-1\/2|remis|draw|seri|=)$/.test(s)) return { w: .5, b: .5 };
  if (/^(1-0|\+-|\+\/-|1:0)$/.test(s)) return { w: 1, b: 0 };
  if (/^(0-1|-\+|-\/\+|0:1)$/.test(s)) return { w: 0, b: 1 };
  if (/^(0-0|--|-\/-)$/.test(s)) return { w: 0, b: 0 };
  return null;
}

function getRows(sheetName) {
  const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  return values.filter(r => r.some(v => String(v).trim() !== ""));
}

function setConfigValue(k, v) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.config);
  const data = sh.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (key(data[r][0]) === k) { sh.getRange(r + 1, 2).setValue(v); return; }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([[k, v]]);
}

/* ───────── Mesin pairing ───────── */

function generateNextRound() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();

  const cfg = {};
  getRows(SHEETS.config).forEach(r => { const k = key(r[0]); if (k) cfg[k] = norm(r[1]); });
  const totalBabak = parseInt(cfg.total_babak, 10) || 7;

  const players = getRows(SHEETS.peserta)
    .map(r => ({ nama: norm(r[1]), klub: norm(r[2]), status: norm(r[3]) }))
    .filter(p => p.nama && !/^(wd|mundur|keluar)$/i.test(p.status));

  if (players.length < 2) { ui.alert("Peserta aktif kurang dari 2 orang. Cek tab PESERTA."); return; }

  const games = getRows(SHEETS.pairing).map(r => ({
    babak: parseInt(String(r[0]).replace(/\D+/g, ""), 10) || 0,
    putih: norm(r[2]), hasil: norm(r[3]), hitam: norm(r[4])
  })).filter(g => g.babak);

  const currentRound = games.reduce((m, g) => Math.max(m, g.babak), 0);
  const nextRound = currentRound + 1;

  if (currentRound >= totalBabak) {
    ui.alert(`Turnamen sudah di babak terakhir (${totalBabak}). Tidak ada babak berikutnya.`);
    return;
  }

  if (currentRound > 0) {
    const belum = games.filter(g => g.babak === currentRound && !g.hasil);
    if (belum.length) {
      ui.alert(`Babak ${currentRound} belum semua selesai — ${belum.length} partai belum ada Hasil. Isi dulu sebelum generate babak berikutnya.`);
      return;
    }
  }

  if (games.some(g => g.babak === nextRound)) {
    const resp = ui.alert(
      `Babak ${nextRound}`,
      "Sudah ada pairing untuk babak ini di tab PAIRING. Timpa (hapus lalu generate ulang)?",
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;
  }

  /* ── Hitung status tiap peserta dari histori PAIRING ── */
  const state = new Map();
  players.forEach(p => state.set(key(p.nama), {
    nama: p.nama, poin: 0, lawan: new Set(), whites: 0, blacks: 0, lastColor: "", hadBye: false
  }));

  games.forEach(g => {
    if (!g.hasil) return;
    const res = parseHasil(g.hasil);
    if (!res) return;
    const bye = isBye(g.hitam);
    const pw = state.get(key(g.putih));
    const pb = bye ? null : state.get(key(g.hitam));
    if (pw) {
      pw.poin += res.w;
      if (bye) pw.hadBye = true;
      else { pw.whites++; pw.lastColor = "w"; if (pb) pw.lawan.add(key(g.hitam)); }
    }
    if (pb) {
      pb.poin += res.b; pb.blacks++; pb.lastColor = "b"; if (pw) pb.lawan.add(key(g.putih));
    }
  });

  let pool = players.map(p => state.get(key(p.nama))).filter(Boolean);

  /* ── Bye kalau ganjil ── */
  let byePlayer = null;
  if (pool.length % 2 === 1) {
    const belumBye = pool.filter(p => !p.hadBye);
    const kandidat = belumBye.length ? belumBye : pool;
    byePlayer = currentRound === 0
      ? kandidat[Math.floor(Math.random() * kandidat.length)]
      : kandidat.slice().sort((a, b) => a.poin - b.poin)[0];
    pool = pool.filter(p => p !== byePlayer);
  }

  /* ── Urutkan: babak 1 acak murni, babak selanjutnya berdasar poin ── */
  if (currentRound === 0) {
    for (let i = pool.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [pool[i], pool[j]] = [pool[j], pool[i]];
    }
  } else {
    pool.sort((a, b) => b.poin - a.poin || Math.random() - 0.5);
  }

  /* ── Pasangkan: 1) lawan terdekat skor yang belum pernah ketemu di pool
        2) kalau gaada, tuker — colek salah satu sisi pasangan yang SUDAH
           terbentuk yang belum pernah ketemu p, sisi yang tergusur balik
           ke pool buat dicari pasangan baru lagi
        3) kalau tuker juga gaada yang bisa, baru rematch terpaksa ── */
  const pairs = [];              // { a, b }
  const lockedForSwap = new Set(); // index pairs yang udah dipakai buat tukeran, gak boleh dibongkar lagi (cegah tuker bolak-balik)
  const forcedRematch = [];

  while (pool.length) {
    const p = pool.shift();

    /* 1) lawan terdekat skor yang belum pernah ketemu */
    const idxLangsung = pool.findIndex(q => !p.lawan.has(key(q.nama)));
    if (idxLangsung !== -1) {
      const q = pool.splice(idxLangsung, 1)[0];
      pairs.push({ a: p, b: q });
      continue;
    }

    /* 2) tuker sama pasangan yang sudah terbentuk */
    let swapped = false;
    for (let i = 0; i < pairs.length; i++) {
      if (lockedForSwap.has(i)) continue;
      const { a, b } = pairs[i];
      if (!p.lawan.has(key(a.nama))) {
        pairs[i] = { a: p, b };
        lockedForSwap.add(i);
        pool.unshift(a);      // a balik ke pool, giliran dia dicariin pasangan baru
        swapped = true;
        break;
      }
      if (!p.lawan.has(key(b.nama))) {
        pairs[i] = { a, b: p };
        lockedForSwap.add(i);
        pool.unshift(b);
        swapped = true;
        break;
      }
    }
    if (swapped) continue;

    /* 3) rematch terpaksa — beneran gaada pilihan lain */
    const q = pool.shift();
    pairs.push({ a: p, b: q });
    forcedRematch.push(`${p.nama} vs ${q.nama}`);
  }

  /* ── Urutan meja: total poin pasangan tertinggi = meja 1 ── */
  pairs.sort((x, y) => (y.a.poin + y.b.poin) - (x.a.poin + x.b.poin));

  /* ── Warna: paling sedikit pegang putih dapat putih ── */
  function assignColor(a, b) {
    const skor = p => p.whites - p.blacks;
    if (skor(a) < skor(b)) return [a, b];
    if (skor(a) > skor(b)) return [b, a];
    if (a.lastColor === "b" && b.lastColor !== "b") return [a, b];
    if (b.lastColor === "b" && a.lastColor !== "b") return [b, a];
    return Math.random() < .5 ? [a, b] : [b, a];
  }

  const newRows = pairs.map((pair, i) => {
    const [w, b] = assignColor(pair.a, pair.b);
    return [nextRound, i + 1, w.nama, "", b.nama];
  });
  if (byePlayer) newRows.push([nextRound, pairs.length + 1, byePlayer.nama, "1-0", "BYE"]);

  /* ── Hapus baris lama babak ini kalau ditimpa ── */
  const sh = ss.getSheetByName(SHEETS.pairing);
  const data = sh.getDataRange().getValues();
  for (let r = data.length - 1; r >= 1; r--) {
    const b = parseInt(String(data[r][0]).replace(/\D+/g, ""), 10) || 0;
    if (b === nextRound) sh.deleteRow(r + 1);
  }

  sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
  setConfigValue("babak_aktif", String(nextRound));

  let msg = `Babak ${nextRound} digenerate: ${newRows.length} meja.`;
  if (byePlayer) msg += `\nBye: ${byePlayer.nama}.`;
  if (forcedRematch.length) msg += `\n\nPeringatan — terpaksa rematch (kehabisan lawan baru):\n` + forcedRematch.join("\n");
  ui.alert(msg);
}

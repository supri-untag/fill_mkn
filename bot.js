import { chromium } from "playwright";
import xlsx from "xlsx";

/** ===========================
 *  CONFIG
 *  =========================== */
const FORM_URL =
  "https://docs.google.com/forms/d/e/1FAIpQLSdMijISZi6DwNfJFTE-RCUAKwbtaWuPbjNMU-cFbq4W-Q5byg/viewform?usp=dialog";

const SUBMIT = true; // false = hanya isi (tidak kirim)
const DEBUG_DUMP = false; // true = print judul pertanyaan + opsi, lalu stop
const DELAY_MS = 100;
const MAX_STEPS = 10;
const AFTER_SUBMIT_WAIT_MS = 2_000;

let STOP = false;
process.on("SIGINT", () => {
  STOP = true;
  console.log("\n🛑 Ctrl+C diterima. Stop aman setelah step ini...");
});

/** ===========================
 *  UTILS
 *  =========================== */
function norm(s) {
  return String(s || "")
    .toLowerCase()
    .replace(/\u00a0/g, " ")
    .replace(/[()]/g, "")
    .replace(/[\/\-]/g, " ")
    .replace(/[^a-z0-9 ]+/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function cleanKey(k) {
  return String(k || "")
    .replace(/^\uFEFF/, "")
    .trim();
}

function get(data, ...keys) {
  if (!data) return "";
  const map = {};
  for (const k of Object.keys(data)) map[cleanKey(k)] = data[k];

  for (const k of keys) {
    const kk = cleanKey(k);
    if (map[kk] != null && String(map[kk]).trim() !== "") return map[kk];
  }
  return "";
}

/** Read XLSX -> array of objects (header row as keys) */
function readXlsx(path, sheetName) {
  const wb = xlsx.readFile(path);
  const name = sheetName || wb.SheetNames[0];
  const ws = wb.Sheets[name];
  if (!ws) throw new Error(`Sheet tidak ditemukan: ${name}`);

  const rows = xlsx.utils.sheet_to_json(ws, { defval: "" });

  return rows.map((row) => {
    const out = {};
    for (const [k, v] of Object.entries(row)) out[cleanKey(k)] = v;
    return out;
  });
}

async function ensureFound(locator, what) {
  const n = await locator.count();
  if (!n) throw new Error(`Tidak ketemu: ${what}`);
}

async function waitFormReady(page) {
  await page.waitForLoadState("domcontentloaded");
  await page.waitForLoadState("networkidle").catch(() => {});
  await page
    .locator("div.geS5n")
    .first()
    .waitFor({ state: "visible", timeout: 20000 });
}

async function pickBestTextInput(q) {
  const input = q
    .locator('input.whsOnd[type="text"], input[jsname="YPqjbf"][type="text"]')
    .first();
  if (await input.count()) return input;

  const ta = q.locator("textarea").first();
  if (await ta.count()) return ta;

  return q.locator("input, textarea").first();
}

/** Blok pertanyaan: pakai role heading (lebih stabil) */
async function pickBlock(page, pattern, label) {
  const q = page
    .locator("div.geS5n")
    .filter({
      has: page.locator('[role="heading"]').filter({ hasText: pattern }),
    })
    .first();

  if (await q.count()) return q;
  throw new Error(`Tidak ketemu: ${label} ${pattern}`);
}

/** ✅ Tambahan: fillText (sebelumnya belum ada di file Anda) */
async function fillText(page, questionRegex, value) {
  if (STOP) return;
  if (value == null || String(value).trim() === "") return;

  const q = await pickBlock(page, questionRegex, "Pertanyaan (text):");
  await q.scrollIntoViewIfNeeded().catch(() => {});

  const input = await pickBestTextInput(q);
  await ensureFound(input, `Input untuk: ${questionRegex}`);
  await input.waitFor({ state: "visible" });

  await input.click({ clickCount: 3, force: true });
  await input.fill("");
  await input.type(String(value), { delay: 10 });
}

/** Contoh khusus: Nama Alumni */
async function fillNamaAlumni(page, value) {
  if (STOP) return;
  if (value == null || String(value).trim() === "") {
    console.log("⚠️ Nama Alumni dari Excel kosong. Cek header!");
    return;
  }
  const wanted = String(value).trim();

  const q = page
    .locator("div.geS5n")
    .filter({
      has: page.locator('[role="heading"]').filter({ hasText: /Nama Alumni/i }),
    })
    .first();

  await ensureFound(q, 'Blok "Nama Alumni"');
  await q.scrollIntoViewIfNeeded().catch(() => {});

  const input = q.locator('input.whsOnd[type="text"], textarea').first();
  await ensureFound(input, "Input Nama Alumni");
  await input.waitFor({ state: "visible" });

  for (let attempt = 1; attempt <= 6; attempt++) {
    if (STOP) return;

    await input.click({ clickCount: 3, force: true });
    await input.fill("");
    await input.type(wanted, { delay: 10 });

    const v = (await input.inputValue()).trim();
    if (v === wanted) return;

    await page.waitForTimeout(150);
  }

  // fallback DOM set
  const handle = await input.elementHandle();
  await page.evaluate(
    (el, val) => {
      el.focus();
      el.value = val;
      el.dispatchEvent(new Event("input", { bubbles: true }));
      el.dispatchEvent(new Event("change", { bubbles: true }));
      el.blur();
    },
    handle,
    wanted,
  );

  const finalVal = (await input.inputValue()).trim();
  if (finalVal !== wanted)
    throw new Error("Nama Alumni gagal terisi (verifikasi).");
}

async function pickRadio(page, questionRegex, optionText) {
  if (STOP) return;
  if (optionText == null || String(optionText).trim() === "") return;

  const q = await pickBlock(page, questionRegex, "Pertanyaan (radio):");
  await q.scrollIntoViewIfNeeded().catch(() => {});

  const radios = q.locator('div[role="radio"]');
  const rn = await radios.count();
  if (rn === 0)
    throw new Error(
      `Pertanyaan ini tidak punya radio. Regex: ${questionRegex}`,
    );

  const wantedRaw = String(optionText).trim();
  const wanted = norm(wantedRaw);

  // exact
  for (let i = 0; i < rn; i++) {
    const el = radios.nth(i);
    const aria = norm((await el.getAttribute("aria-label")) || "");
    const txt = norm(await el.innerText());
    if (txt === wanted || aria === wanted) {
      await el.click({ force: true });
      return;
    }
  }

  // fuzzy
  for (let i = 0; i < rn; i++) {
    const el = radios.nth(i);
    const aria = norm((await el.getAttribute("aria-label")) || "");
    const txt = norm(await el.innerText());
    if (
      txt.includes(wanted) ||
      aria.includes(wanted) ||
      wanted.includes(txt) ||
      wanted.includes(aria)
    ) {
      await el.click({ force: true });
      return;
    }
  }

  throw new Error(
    `Opsi "${wantedRaw}" tidak ketemu pada pertanyaan: ${questionRegex}`,
  );
}

async function pickMatrix(page, matrixRegex, rowLabel, colLabel) {
  if (STOP) return;
  if (colLabel == null || String(colLabel).trim() === "") return;

  const q = await pickBlock(page, matrixRegex, "Pertanyaan (matrix):");
  await q.scrollIntoViewIfNeeded().catch(() => {});

  const rowWanted = norm(rowLabel);
  const colWanted = norm(colLabel);

  const radios = q.locator('div[role="radio"]');
  const n = await radios.count();
  if (n === 0)
    throw new Error(`Matrix tidak punya radio untuk: ${matrixRegex}`);

  for (let attempt = 1; attempt <= 3; attempt++) {
    if (STOP) return;

    for (let i = 0; i < n; i++) {
      const el = radios.nth(i);
      const aria = norm((await el.getAttribute("aria-label")) || "");
      if (aria.includes(rowWanted) && aria.includes(colWanted)) {
        await el.scrollIntoViewIfNeeded().catch(() => {});
        await el.click({ force: true });
        return;
      }
    }
    await page.waitForTimeout(200);
  }

  throw new Error(
    `Matrix cell tidak ketemu: row="${rowLabel}" col="${colLabel}"`,
  );
}

async function clickFirst(page, namesRegex) {
  const btn = page.getByRole("button", { name: namesRegex }).first();
  if (await btn.count()) {
    await btn.click({ force: true });
    return true;
  }
  return false;
}

async function submitFlow(page) {
  for (let step = 0; step < MAX_STEPS; step++) {
    if (STOP) return false;

    // Kalau tombol KIRIM/SUBMIT ada, klik dan selesai
    const submitted = await clickFirst(page, /kirim|submit/i);
    if (submitted) {
      // tunggu perpindahan halaman konfirmasi
      await page.waitForLoadState("domcontentloaded").catch(() => {});
      await page.waitForLoadState("networkidle").catch(() => {});

      // (opsional) tunggu tanda konfirmasi (kadang teksnya beda-beda)
      // aman kalau tidak ketemu, karena kita lanjut
      await page
        .locator(
          "text=/tanggapan.*direkam|response.*recorded|terima kasih|thank you/i",
        )
        .first()
        .waitFor({ state: "visible", timeout: 8000 })
        .catch(() => {});

      // ✅ tunggu 10 detik setelah submit
      await page.waitForTimeout(AFTER_SUBMIT_WAIT_MS);

      // ✅ langsung refresh/buka form baru
      await page.goto(FORM_URL, { waitUntil: "domcontentloaded" });
      await waitFormReady(page);

      return true;
    }

    // kalau belum ada submit, cari NEXT/BERIKUTNYA
    const moved = await clickFirst(page, /berikutnya|next/i);
    if (moved) {
      await page.waitForTimeout(800);
      continue;
    }

    // tidak ada next dan tidak ada submit
    return false;
  }

  return false;
}

/** DEBUG: print semua judul pertanyaan dan opsi */
async function dumpQuestions(page) {
  const blocks = page.locator("div.geS5n");
  const n = await blocks.count();
  console.log(`\n=== DEBUG DUMP: ditemukan ${n} blok pertanyaan ===`);
  for (let i = 0; i < n; i++) {
    const b = blocks.nth(i);
    const title = (
      await b
        .locator('[role="heading"]')
        .first()
        .innerText()
        .catch(() => "")
    ).trim();
    if (!title) continue;

    console.log(`\n[Q${i + 1}] ${title}`);

    const radios = b.locator('div[role="radio"]');
    const rn = await radios.count();
    if (rn) {
      const opts = [];
      for (let j = 0; j < rn; j++) {
        const el = radios.nth(j);
        const aria = ((await el.getAttribute("aria-label")) || "").trim();
        const txt = (await el.innerText().catch(() => "")).trim();
        opts.push(aria || txt);
      }
      console.log("  - options:", opts.filter(Boolean));
    }

    const inputs = await b.locator("input, textarea").count();
    if (inputs) console.log("  - has input/textarea:", inputs);
  }
  console.log("\n=== END DEBUG DUMP ===\n");
}

/** ===========================
 *  MAIN PER ROW
 *  =========================== */
async function runOne(page, data, alreadyOnForm = false) {
  if (!alreadyOnForm) {
    await page.goto(FORM_URL, { waitUntil: "domcontentloaded" });
    await waitFormReady(page);
  }

  if (DEBUG_DUMP) {
    await dumpQuestions(page);
    return "DEBUG_ONLY";
  }

  const nama = get(data, "Nama Alumni*", "Nama Alumni", "Nama");
  await fillNamaAlumni(page, nama);

  // Text
  await fillText(
    page,
    /Tahun\s+Lulus/i,
    get(data, "Tahun Lulus*", "Tahun Lulus"),
  );
  await fillText(
    page,
    /Nomor\s+(Telephone|Telepon)\/HP/i,
    get(
      data,
      "Nomor Telephone/HP*",
      "Nomor Telephone/HP",
      "Nomor Telepon/HP",
      "No HP",
      "Nomor HP",
    ),
  );

  // ✅ FIX: Judul form Anda panjang + ada kata "perkerjaan"
  await pickRadio(
    page,
    /sejak.*lulus.*status.*(pekerjaan|perkerjaan).*saat\s+ini/i,
    get(data, "Status pekerjaan saat ini*", "Status pekerjaan saat ini"),
  );

  await pickRadio(
    page,
    /waktu.*(memperoleh|mendapat).*pekerjaan/i,
    get(data, "Waktu memperoleh pekerjaan*", "Waktu memperoleh pekerjaan"),
  );

  await fillText(
    page,
    /lokasi.*bekerja|lokasi.*tempat.*bekerja/i,
    get(data, "Lokasi tempat bekerja*", "Lokasi tempat bekerja"),
  );

  await pickRadio(
    page,
    /jenis.*(perusahaan|instansi|institusi)/i,
    get(
      data,
      "Jenis perusahaan/instansi/institusi*",
      "Jenis perusahaan/instansi/institusi",
    ),
  );

  await fillText(
    page,
    /nama\s+(perusahaan|kantor)/i,
    get(data, "Nama perusahaan/kantor*", "Nama perusahaan/kantor"),
  );

  await pickRadio(
    page,
    /kesesuaian.*(ilmu|pekerjaan)/i,
    get(
      data,
      "Kesesuaian ilmu dengan pekerjaan*",
      "Kesesuaian ilmu dengan pekerjaan",
    ),
  );

  await pickRadio(
    page,
    /tingkat\s+pendidikan.*(tepat|sesuai)|paling\s+sesuai/i,
    get(
      data,
      "Tingkat pendidikan paling sesuai*",
      "Tingkat pendidikan paling sesuai",
    ),
  );

  // MATRIX
  const matrixSaatLulus = /saat\s+lulus.*kompetensi/i;
  const matrixDibutuhkan = /saat\s+ini.*kompetensi/i;
  const kompetensiRows = [
    "Etika",
    "Keahlian berdasarkan bidang ilmu",
    "Bahasa Inggris",
    "Penggunaan Teknologi Informasi",
    "Komunikasi",
    "Kerja sama tim",
    "Pengembangan",
  ];

  for (const r of kompetensiRows) {
    await pickMatrix(
      page,
      matrixSaatLulus,
      r,
      get(
        data,
        `Kompetensi saat lulus - ${r}*`,
        `Kompetensi saat lulus - ${r}`,
      ),
    );
    await pickMatrix(
      page,
      matrixDibutuhkan,
      r,
      get(
        data,
        `Kompetensi dibutuhkan saat ini - ${r}*`,
        `Kompetensi dibutuhkan saat ini - ${r}`,
      ),
    );
  }

  // Metode pembelajaran (matrix lain) — kalau ini memang matrix di form Anda, biarkan.
  // Jika bukan matrix, nanti kita sesuaikan berdasarkan DEBUG_DUMP.
  const matrixMetode = /metode\s+pembelajaran|penekanan.*metode/i;
  const metodeRows = [
    "Perkuliahan",
    "Demonstrasi",
    "Partisipasi dalam proyek riset",
    "Praktikum",
    "Kerja Lapangan",
    "Diskusi",
  ];
  for (const r of metodeRows) {
    await pickMatrix(
      page,
      matrixMetode,
      r,
      get(data, `Metode pembelajaran - ${r}*`, `Metode pembelajaran - ${r}`),
    );
  }

  await fillText(page, /Kritik/i, get(data, "Kritik"));
  await fillText(page, /Saran/i, get(data, "Saran"));

  if (SUBMIT) {
    const ok = await submitFlow(page);
    if (!ok)
      throw new Error("Gagal submit: tombol Next/Submit tidak ditemukan.");
  }
}

/** ===========================
 *  RUNNER
 *  =========================== */
(async () => {
  const file = process.argv[2] || "responses.xlsx";
  const sheet = process.argv[3]; // opsional: nama sheet
  const rows = readXlsx(file, sheet);

  console.log(
    `Loaded ${rows.length} row(s) from: ${file}${sheet ? ` (sheet: ${sheet})` : ""}`,
  );
  console.log("DEBUG headers:", Object.keys(rows[0] || {}));

  const browser = await chromium.launch({
    headless: false,
    args: ["--disable-blink-features=AutomationControlled"],
  });

  const context = await browser.newContext({
    viewport: { width: 1280, height: 720 },
  });
  const page = await context.newPage();

  for (let i = 0; i < rows.length; i++) {
    if (STOP) break;
    console.log(`\nFilling row ${i + 1}/${rows.length}...`);

    try {
      const result = await runOne(page, rows[i]);

      if (result === "DEBUG_ONLY") {
        console.log(
          "DEBUG selesai. Matikan DEBUG_DUMP untuk eksekusi isi/kirim.",
        );
        break;
      }

      console.log(`✅ Done row ${i + 1}/${rows.length}`);
      await page.waitForTimeout(DELAY_MS);
    } catch (err) {
      console.error(`❌ Error di row ${i + 1}:`, err?.message || err);
      try {
        await page.screenshot({
          path: `error_row_${i + 1}.png`,
          fullPage: true,
        });
        console.log(`📸 Screenshot saved: error_row_${i + 1}.png`);
      } catch {}
    }
  }

  await browser.close().catch(() => {});
  console.log("\n✅ Selesai.");
})();

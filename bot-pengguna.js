import { chromium } from "playwright";
import xlsx from "xlsx";

/** ===========================
 *  CONFIG
 *  =========================== */
const FORM_URL =
  "https://docs.google.com/forms/d/e/1FAIpQLScH7AzrUW5yblW0GHyYH8zT1wQ-p6zApENSxt1PRGV-D0Z-lw/viewform?usp=dialog";

const SUBMIT = true; // ✅ AUTO SUBMIT
const DEBUG_DUMP = false;
const DELAY_MS = 250;

/** anti terlalu cepat */
const TYPE_DELAY = 12;
const HUMAN_DELAY_MIN = 120;
const HUMAN_DELAY_MAX = 420;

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

function randInt(min, max) {
  return Math.floor(Math.random() * (max - min + 1)) + min;
}

async function humanDelay(page) {
  await page.waitForTimeout(randInt(HUMAN_DELAY_MIN, HUMAN_DELAY_MAX));
}

async function ensureFound(locator, what) {
  const n = await locator.count();
  if (!n) throw new Error(`Tidak ketemu: ${what}`);
}

async function safeGoto(page, url, tries = 3) {
  let lastErr;
  for (let i = 1; i <= tries; i++) {
    try {
      await page.goto(url, { waitUntil: "domcontentloaded", timeout: 60000 });
      return true;
    } catch (e) {
      lastErr = e;
      console.log(`⚠️ goto gagal (${i}/${tries}): ${e?.message || e}`);
      await page.waitForTimeout(900 * i);
    }
  }
  throw lastErr;
}

async function getFreshPage(context, oldPage) {
  try {
    if (oldPage && !oldPage.isClosed()) return oldPage;
  } catch {}
  return await context.newPage();
}

async function waitFormReady(page) {
  await page.waitForLoadState("domcontentloaded");
  await page.waitForLoadState("networkidle").catch(() => {});
  await page
    .locator("div.geS5n")
    .first()
    .waitFor({ state: "visible", timeout: 25000 });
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

/** Blok pertanyaan by heading + fallback hasText */
async function pickBlock(page, pattern, label) {
  const byHeading = page
    .locator("div.geS5n")
    .filter({
      has: page.locator('[role="heading"]').filter({ hasText: pattern }),
    })
    .first();
  if (await byHeading.count()) return byHeading;

  const byText = page.locator("div.geS5n").filter({ hasText: pattern }).first();
  if (await byText.count()) return byText;

  throw new Error(`Tidak ketemu: ${label} ${pattern}`);
}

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
  await humanDelay(page);
  await input.type(String(value), { delay: TYPE_DELAY });
  await humanDelay(page);
}

/** OPTIONAL: jika field tidak ada → skip, bukan error */
async function fillTextOptional(page, questionRegex, value) {
  if (STOP) return;
  if (value == null || String(value).trim() === "") return;

  try {
    await fillText(page, questionRegex, value);
  } catch {
    console.log(`ℹ️ Skip text (tidak ada field): ${questionRegex}`);
  }
}

/** Convert score 1-4 -> label kolom grid */
function scoreToLabel(score) {
  const s = Number(String(score).trim());
  if (s === 1) return "Kurang";
  if (s === 2) return "Cukup";
  if (s === 3) return "Baik";
  if (s === 4) return "Sangat Baik";
  return String(score || "").trim();
}

/** ===========================
 *  TOKEN MATCHING (FIX GRID)
 *  =========================== */
function tokens(s) {
  return norm(s)
    .split(" ")
    .filter(Boolean)
    .filter((t) => t.length >= 3);
}

function hasAllTokens(hay, toks) {
  return toks.every((t) => hay.includes(t));
}

async function pickGridScale(page, sectionRegex, rowLabelOrList, scoreOrLabel) {
  if (STOP) return;

  const colLabel = scoreToLabel(scoreOrLabel);
  if (!colLabel) return;

  const q = await pickBlock(page, sectionRegex, "Section (grid):");
  await q.scrollIntoViewIfNeeded().catch(() => {});

  const colToks = tokens(colLabel);
  const candidates = Array.isArray(rowLabelOrList)
    ? rowLabelOrList
    : [rowLabelOrList];

  const radios = q.locator('div[role="radio"]');
  const n = await radios.count();
  if (n === 0) throw new Error(`Grid tidak punya radio untuk: ${sectionRegex}`);

  for (let attempt = 1; attempt <= 3; attempt++) {
    for (const cand of candidates) {
      const rowToks = tokens(cand);

      for (let i = 0; i < n; i++) {
        const el = radios.nth(i);
        const aria = norm((await el.getAttribute("aria-label")) || "");

        if (hasAllTokens(aria, rowToks) && hasAllTokens(aria, colToks)) {
          await el.scrollIntoViewIfNeeded().catch(() => {});
          await el.click({ force: true });
          await humanDelay(page);
          return;
        }
      }
    }
    await page.waitForTimeout(200);
  }

  console.warn(
    `[WARN] Grid cell tidak ketemu: row="${candidates[0]}" col="${colLabel}"`,
  );
}

/** DEBUG dump */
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
      const sample = [];
      for (let j = 0; j < Math.min(rn, 10); j++) {
        const el = radios.nth(j);
        sample.push(((await el.getAttribute("aria-label")) || "").trim());
      }
      console.log("  - aria sample:", sample.filter(Boolean));
    }

    const inputs = await b.locator("input, textarea").count();
    if (inputs) console.log("  - has input/textarea:", inputs);
  }
  console.log("\n=== END DEBUG DUMP ===\n");
}

/** ===========================
 *  SUBMIT HELPERS
 *  =========================== */
async function clickSubmit(page) {
  // tombol submit biasanya button role=button dengan text "Kirim" atau "Submit"
  const btn = page
    .locator('div[role="button"]')
    .filter({ hasText: /kirim|submit|send/i })
    .first();

  await ensureFound(btn, "Tombol Kirim/Submit");
  await btn.scrollIntoViewIfNeeded().catch(() => {});
  await humanDelay(page);
  await btn.click({ force: true });
}

async function waitSubmitSuccess(page) {
  // setelah submit, biasanya ada teks "Jawaban Anda telah direkam."
  const ok = page.locator(
    "text=/jawaban anda telah direkam|response has been recorded|terima kasih/i",
  );
  await ok
    .first()
    .waitFor({ state: "visible", timeout: 30000 })
    .catch(() => {});
}

async function goNextForNewResponse(page) {
  // beberapa form menampilkan tombol "Kirim tanggapan lain" / "Submit another response"
  const another = page
    .locator('a, div[role="button"]')
    .filter({
      hasText:
        /kirim tanggapan lain|submit another response|isi tanggapan lain|another response/i,
    })
    .first();

  if (await another.count()) {
    await another.click({ force: true });
    await waitFormReady(page);
    return true;
  }

  // fallback: langsung buka URL form lagi
  await safeGoto(page, FORM_URL, 3);
  await waitFormReady(page);
  return true;
}

/** ===========================
 *  MAIN PER ROW
 *  =========================== */
async function runOne(page, data) {
  await safeGoto(page, FORM_URL, 3);
  await waitFormReady(page);

  if (DEBUG_DUMP) {
    await dumpQuestions(page);
    return "DEBUG_ONLY";
  }

  /** ===== TEXT ===== */
  await fillText(page, /nama/i, get(data, "Nama"));
  await fillText(
    page,
    /instansi|perusahaan/i,
    get(data, "Instansi / Perusahaan"),
  );
  await fillTextOptional(
    page,
    /jabatan|posisi|pekerjaan|kedudukan/i,
    get(data, "Jabatan"),
  );
  await fillText(
    page,
    /yang\s+dinilai|nama\s+yang\s+dinilai/i,
    get(data, "Nama Yang Dinilai"),
  );
  await fillText(page, /tahun\s+lulus/i, get(data, "Tahun Lulus"));

  /** ===== SECTION TITLES ===== */
  const S_INTEGRITAS = /integritas|etika|moral/i;
  const S_KEAHLIAN = /keahlian|profesional/i;
  const S_BAHASA = /bahasa\s+asing|bahasa\s+inggris/i;
  const S_TEKNO = /penguasaan\s+teknologi|teknologi/i;
  const S_KOM = /kemampuan\s+berkomunikasi|komunikasi/i;
  const S_TIM = /kerja\s*sama\s*tim|kerjasama\s*tim|tim/i;
  const S_PENG = /pengembangan\s*diri|pengembangan/i;
  const S_TATA = /tata\s+kelola|perencanaan|organisir|monitor/i;
  const S_TOTAL = /keseluruhan|kualitas\s+secara\s+keseluruhan/i;

  /** GRID – INTEGRITAS */
  await pickGridScale(
    page,
    S_INTEGRITAS,
    "kedisipilinan bekerja",
    get(data, "INTEGRITAS - Kedisipilinan dalam bekerja"),
  );
  await pickGridScale(
    page,
    S_INTEGRITAS,
    "kejujuran bekerja",
    get(data, "INTEGRITAS - Kejujuran dalam bekerja"),
  );
  await pickGridScale(
    page,
    S_INTEGRITAS,
    "motivasi kerja",
    get(data, "INTEGRITAS - Motivasi Kerja"),
  );
  await pickGridScale(
    page,
    S_INTEGRITAS,
    "etos kerja",
    get(data, "INTEGRITAS - Etos Kerja"),
  );
  await pickGridScale(
    page,
    S_INTEGRITAS,
    "moralitas",
    get(data, "INTEGRITAS - Moralitas"),
  );
  await pickGridScale(
    page,
    S_INTEGRITAS,
    "etika perilaku",
    get(data, "INTEGRITAS - Etika dalam perilaku"),
  );

  /** GRID – KEAHLIAN */
  await pickGridScale(
    page,
    S_KEAHLIAN,
    ["menerapkan keahlian pekerjaan", "keahlian keilmuan pekerjaan"],
    get(
      data,
      "KEAHLIAN - Kemampuan menerapkan keahlian/keilmuan dalam pekerjaan",
    ),
  );
  await pickGridScale(
    page,
    S_KEAHLIAN,
    "produktivitas kerja",
    get(data, "KEAHLIAN - Produktivitas Kerja"),
  );
  await pickGridScale(
    page,
    S_KEAHLIAN,
    "inovasi",
    get(data, "KEAHLIAN - Inovasi"),
  );
  await pickGridScale(
    page,
    S_KEAHLIAN,
    ["menyelesaikan permasalahan pekerjaan", "menyelesaikan masalah pekerjaan"],
    get(
      data,
      "KEAHLIAN - Kemampuan menyelesaikan permasalahan dalam pekerjaan",
    ),
  );
  await pickGridScale(
    page,
    S_KEAHLIAN,
    "beradaptasi lingkungan kerja",
    get(data, "KEAHLIAN - Kemampuan beradaptasi dengan lingkungan kerja"),
  );
  await pickGridScale(
    page,
    S_KEAHLIAN,
    "kebutuhan pasar",
    get(data, "KEAHLIAN - Tanggap terhadap kebutuhan pasar"),
  );

  /** GRID – BAHASA ASING */
  await pickGridScale(
    page,
    S_BAHASA,
    ["bahasa inggris", "berbahasa inggris"],
    get(data, "BAHASA ASING - Kemampuan berbahasa Bahasa Inggris"),
  );
  await pickGridScale(
    page,
    S_BAHASA,
    "kepercayaan diri",
    get(data, "BAHASA ASING - Kepercayaan diri"),
  );

  /** GRID – TEKNOLOGI */
  await pickGridScale(
    page,
    S_TEKNO,
    ["memanfaatkan teknologi informasi", "teknologi informasi pekerjaan"],
    get(
      data,
      "TEKNOLOGI - Kemampuan memanfaatkan teknologi informasi dalam pekerjaan",
    ),
  );
  await pickGridScale(
    page,
    S_TEKNO,
    ["alat modern tuntutan pekerjaan", "alat modern"],
    get(
      data,
      "TEKNOLOGI - Kemampuan menggunakan alat modern sesuai tuntutan pekerjaan",
    ),
  );

  /** GRID – KOMUNIKASI */
  await pickGridScale(
    page,
    S_KOM,
    ["bahasa baik benar tempat kerja", "berkomunikasi baik benar"],
    get(
      data,
      "KOMUNIKASI - Kemampuan berkomunikasi dengan bahasa yang baik dan benar di tempat kerja",
    ),
  );
  await pickGridScale(
    page,
    S_KOM,
    ["bahasa inggris pekerjaan", "inggris pekerjaan"],
    get(
      data,
      "KOMUNIKASI - Kemampuan menggunakan bahasa Inggris dalam pekerjaan",
    ),
  );
  await pickGridScale(
    page,
    S_KOM,
    ["bahasa asing selain inggris", "asing selain inggris pekerjaan"],
    get(
      data,
      "KOMUNIKASI - Kemampuan menggunakan bahasa asing selain Inggris dalam pekerjaan",
    ),
  );

  /** GRID – TIM */
  await pickGridScale(
    page,
    S_TIM,
    ["bekerjasama kerja tim", "kerja tim"],
    get(data, "TIM - Kemampuan bekerjasama dalam kerja tim"),
  );
  await pickGridScale(
    page,
    S_TIM,
    ["menghargai pendapat", "menerima menghargai"],
    get(
      data,
      "TIM - Kemampuan menerima/menghargai pendapat teman lain dalam tim kerja",
    ),
  );
  await pickGridScale(
    page,
    S_TIM,
    ["berdiskusi bertukar pikiran", "bertukar pikiran"],
    get(
      data,
      "TIM - Kemampuan berdiskusi dan bertukar pikiran dengan teman kerja lain",
    ),
  );
  await pickGridScale(
    page,
    S_TIM,
    ["pemimpin kerja kelompok", "pemimpin kelompok"],
    get(data, "TIM - Kemampuan sebagai pemimpin dalam kerja kelompok"),
  );

  /** GRID – PENGEMBANGAN DIRI */
  await pickGridScale(
    page,
    S_PENG,
    ["mempelajari hal baru", "hal baru kemajuan"],
    get(
      data,
      "PENGEMBANGAN DIRI - Motivasi mempelajari hal baru untuk kemajuan institusi/perusahaan",
    ),
  );
  await pickGridScale(
    page,
    S_PENG,
    ["beradaptasi teknologi baru", "teknologi baru"],
    get(
      data,
      "PENGEMBANGAN DIRI - Kemampuan beradaptasi dengan teknologi baru",
    ),
  );

  /** GRID – TATA KELOLA */
  await pickGridScale(
    page,
    S_TATA,
    "perencanaan kerja",
    get(data, "TATA KELOLA - Kemampuan dalam perencanaan kerja"),
  );
  await pickGridScale(
    page,
    S_TATA,
    ["mengorganisir kegiatan", "organisir kegiatan"],
    get(
      data,
      "TATA KELOLA - Kemampuan dalam mengorganisir kegiatan yang berkaitan dengan pekerjaannya",
    ),
  );
  await pickGridScale(
    page,
    S_TATA,
    ["teliti jeli monitor mengawasi", "monitor mengawasi"],
    get(
      data,
      "TATA KELOLA - Kemampuan bekerja teliti dalam memonitor dan mengawasi kegiatan kerja",
    ),
  );
  await pickGridScale(
    page,
    S_TATA,
    ["memperbaiki kekurangan kelemahan", "kekurangan kelemahan berjalan"],
    get(
      data,
      "TATA KELOLA - Kemampuan memperbaiki kekurangan/kelemahan dalam kegiatan yang sedang berjalan",
    ),
  );

  /** GRID – KESELURUHAN */
  await pickGridScale(
    page,
    S_TOTAL,
    ["kualitas lulusan", "penilaian kualitas lulusan"],
    get(
      data,
      "KESELURUHAN - Secara keseluruhan, penilaian saudara terhadap kualitas lulusan",
    ),
  );

  /** Kritik & Saran */
  await fillText(page, /kritik/i, get(data, "Kritik"));
  await fillText(page, /saran/i, get(data, "Saran"));

  /** ===========================
   *  ✅ AUTO SUBMIT
   *  =========================== */
  if (SUBMIT) {
    console.log("🚀 Auto submit...");
    await humanDelay(page);
    await clickSubmit(page);
    await waitSubmitSuccess(page);

    // lanjut ke response baru
    await goNextForNewResponse(page);
    console.log("✅ Submit sukses & siap untuk row berikutnya.");
  } else {
    console.log("✅ Terisi semua. Silakan klik KIRIM manual di browser.");
  }

  return "OK";
}

/** ===========================
 *  RUNNER
 *  =========================== */
(async () => {
  const file =
    process.argv[2] || "template_penilaian_pengguna_lulusan_formbaru.xlsx";
  const sheet = process.argv[3] || "Data";
  const rows = readXlsx(file, sheet);

  console.log(`Loaded ${rows.length} row(s) from: ${file} (sheet: ${sheet})`);
  console.log("DEBUG headers:", Object.keys(rows[0] || {}));

  const browser = await chromium.launch({
    headless: false,
    args: ["--disable-blink-features=AutomationControlled"],
  });

  const context = await browser.newContext({
    viewport: { width: 1280, height: 720 },
  });

  let page = await context.newPage();

  for (let i = 0; i < rows.length; i++) {
    if (STOP) break;

    const rowId = get(rows[i], "row_id");
    const nama = get(rows[i], "Nama");
    if (!rowId && !nama) continue;

    page = await getFreshPage(context, page);

    console.log(`\nMengisi row_id=${rowId} | Nama=${nama} ...`);
    try {
      const res = await runOne(page, rows[i]);
      if (res === "DEBUG_ONLY") break;

      console.log(`✅ Done row ${i + 1}/${rows.length}`);
      await page.waitForTimeout(DELAY_MS);
    } catch (err) {
      console.error(`❌ Error row ${i + 1}:`, err?.message || err);

      try {
        page = await getFreshPage(context, page);
        if (page && !page.isClosed()) {
          await page.screenshot({
            path: `error_row_${i + 1}.png`,
            fullPage: true,
          });
          console.log(`📸 Screenshot saved: error_row_${i + 1}.png`);
        }
      } catch {}

      continue;
    }
  }

  await browser.close().catch(() => {});
  console.log("\n✅ Selesai.");
})();

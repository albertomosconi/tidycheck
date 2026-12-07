/**
 * End-to-end test in Word desktop (Windows).
 *
 *   npm run e2e                          build (development) and test every document in test/docs
 *   npm run e2e -- --no-build            reuse dist/
 *   npm run e2e -- --doc headings.docx   one document only
 *   npm run e2e -- --heavy               also time a ~70 MB thesis full of photos (generated into .e2e/heavy-src)
 *
 * How it works (nothing is installed on the machine, no admin rights needed):
 *  - dist/ is served on https://localhost:3000 with a throw-away self-signed certificate (.e2e/certs);
 *  - the add-in is sideloaded through HKCU\...\WEF\Developer (a previous registration is restored afterwards);
 *  - every test document is copied to .e2e/docs with a task-pane part that opens the add-in automatically;
 *  - Word is started with WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS so the task pane's WebView2 accepts the
 *    certificate and exposes the DevTools protocol on port 9222; the test drives the pane through
 *    window.__tidyCheck (src/taskpane/testHooks.ts) exactly like a click in the UI would;
 *  - only the test's own copies are closed (without saving) and Word is quit when nothing else is open.
 *
 * Word must not be running when the test starts: the debugging switches only apply to a new Word process.
 * Results: console, .e2e/report.json and pane screenshots in .e2e/screenshots.
 */
import fs from "node:fs";
import path from "node:path";
import { execSync } from "node:child_process";
import {
  capturePane,
  captureWordWindow,
  Cdp,
  closeDocs,
  embedTaskpane,
  ensureCerts,
  launchWord,
  listTargets,
  manifestId,
  manifestVersion,
  registerAddin,
  registeredManifest,
  ROOT,
  serveStatic,
  sleep,
  unregisterAddin,
  waitForWordExit,
  withDoc,
  WINWORD,
  wordRunning,
} from "./lib.mjs";

const argv = process.argv.slice(2);
const ONLY = argv.includes("--doc") ? argv[argv.indexOf("--doc") + 1] : null;
const NO_BUILD = argv.includes("--no-build");
const HEAVY = argv.includes("--heavy");

const PORT = 3000;
const DEBUG_PORT = 9222;
const PERF_LIMIT_MS = 5000;
const E2E = path.join(ROOT, ".e2e");
const DOCS_DIR = path.join(ROOT, "test", "docs");
const OUT_DOCS = path.join(E2E, "docs");
const SHOTS = path.join(E2E, "screenshots");
const EXPECTED = JSON.parse(fs.readFileSync(path.join(DOCS_DIR, "expected.json"), "utf8"));
const HEAVY_SRC = path.join(E2E, "heavy-src");
const DOCS = ["clean.docx", "headings.docx", "captions.docx", "styles.docx", "long-thesis.docx", ...(HEAVY ? ["heavy-thesis.docx"] : [])].filter(
  (d) => !ONLY || d === ONLY
);
EXPECTED["heavy-thesis.docx"] = EXPECTED["long-thesis.docx"]; // same text, bigger pictures
const sourceOf = (doc) => (doc === "heavy-thesis.docx" ? path.join(HEAVY_SRC, doc) : path.join(DOCS_DIR, doc));
const T = "window.__tidyCheck";

/* ------------------------------------------------------------- reporting */

const results = [];
const perf = {};
let current = "";

function check(name, ok, detail = "") {
  results.push({ doc: current, name, ok: !!ok, detail });
  console.log(`  ${ok ? "PASS" : "FAIL"}  ${name}${detail ? `  (${detail})` : ""}`);
  return !!ok;
}

/** Whitespace/control-character insensitive text (selection text ends with \r, table cells add \x07). */
const norm = (s) =>
  [...String(s ?? "")]
    .map((ch) => (ch.charCodeAt(0) < 32 ? " " : ch))
    .join("")
    .replace(/\s+/g, " ")
    .trim();

/* ------------------------------------------------------------ Word + pane */

async function debugPortOpen() {
  try {
    await listTargets(DEBUG_PORT);
    return true;
  } catch {
    return false;
  }
}

async function openPane(docPath) {
  for (let i = 0; i < 30 && (await debugPortOpen()); i++) await sleep(500); // previous WebView2 still exiting
  launchWord(docPath, DEBUG_PORT);
  const end = Date.now() + 90000;
  while (Date.now() < end) {
    await sleep(500);
    let targets;
    try {
      targets = await listTargets(DEBUG_PORT);
    } catch {
      continue;
    }
    const t = targets.find((x) => x.type === "page" && x.url.includes("/taskpane.html"));
    if (!t) continue;
    const cdp = await Cdp.connect(t.webSocketDebuggerUrl);
    const hookEnd = Date.now() + 30000;
    while (Date.now() < hookEnd) {
      if (await cdp.eval(`!!${T}`).catch(() => false)) return cdp;
      await sleep(250);
    }
    cdp.close();
    throw new Error("the task pane loaded but the add-in did not start (no test hooks)");
  }
  throw new Error("the task pane did not open within 90 s");
}

async function closeWord(docPath) {
  const out = closeDocs([docPath]);
  if (out === "nocom") throw new Error("could not reach Word through COM to close the test document");
  if (out === "quit" && !(await waitForWordExit(30000))) throw new Error("Word did not exit");
  if (out.startsWith("left")) console.log(`  (Word kept running: ${out} - documents not opened by the test)`);
}

/* ---------------------------------------------------------------- actions */

const ISSUE_FIELDS = `issues: r.issues.map((i) => ({ id: i.id, ruleId: i.ruleId, severity: i.severity, message: i.message, target: i.target }))`;

async function runCheck(cdp) {
  return cdp.eval(
    `${T}.runCheck().then((r) => r && ({ totalMs: r.totalMs, timings: r.timings, paragraphCount: r.paragraphCount, ` +
      `counts: r.counts, notes: r.notes, skipped: r.skipped, ${ISSUE_FIELDS} }))`
  );
}

const state = (cdp, expr) => cdp.eval(`(() => { const s = ${T}.state(); return ${expr}; })()`);
const setCaps = (cdp, patch) => cdp.eval(`${T}.setCaps(${JSON.stringify(patch)})`);
const paragraphText = (cdp, index) =>
  cdp.eval(
    `Word.run(async (ctx) => { const ps = ctx.document.body.paragraphs; ps.load("items/text"); await ctx.sync(); return ps.items[${index}].text; })`
  );

function selectionMatches(target, sel, expectText = target.text) {
  const s = norm(sel);
  if (target.kind === "table") return s.length > 0 && s.includes(norm(expectText));
  if (target.highlightText) return s === norm(target.highlightText);
  return s === norm(expectText);
}

async function navigate(cdp, issue) {
  const res = await cdp.eval(`${T}.navigate(${JSON.stringify(issue.id)})`);
  const sel = await cdp.eval(`${T}.selectionText()`);
  return { res, sel };
}

async function waitFor(cdp, expr, timeoutMs, what) {
  const end = Date.now() + timeoutMs;
  while (Date.now() < end) {
    if (await state(cdp, expr).catch(() => false)) return true;
    await sleep(200);
  }
  throw new Error(`timed out waiting for ${what}`);
}

async function updateConfig(cdp, mutate) {
  await cdp.eval(
    `(() => { const c = ${T}.controller; const cfg = structuredClone(c.getState().config); (${mutate})(cfg); c.updateConfig(cfg); })()`
  );
  await sleep(100);
  await waitFor(cdp, `s.saveState === "saved"`, 10000, "the settings to be saved");
}

/* ----------------------------------------------------- per-document steps */

function compareSignatures(actual, expected) {
  const key = (x) => `${x.rule} | ${x.text}`;
  const a = actual.map(key);
  const e = expected.map(key);
  const missing = e.filter((x) => !a.includes(x));
  const extra = a.filter((x) => !e.includes(x));
  const detail = [`${a.length} issues`, ...missing.map((m) => `missing: ${m}`), ...extra.map((m) => `unexpected: ${m}`)];
  return check("issues identical to test/docs/expected.json (Node pipeline)", JSON.stringify(a) === JSON.stringify(e), detail.join("; "));
}

async function checkNavigationForAll(cdp, issues) {
  const failures = [];
  const kinds = new Set();
  for (const issue of issues) {
    const { res, sel } = await navigate(cdp, issue);
    kinds.add(issue.target.highlightText ? "text in paragraph" : issue.target.kind);
    if (res.status !== "ok" || !selectionMatches(issue.target, sel)) {
      failures.push(`${issue.ruleId} "${norm(issue.target.text).slice(0, 30)}": ${res.status}, selected "${norm(sel).slice(0, 40)}"`);
    }
  }
  check(
    `click-to-jump selects the right place for all ${issues.length} issues`,
    failures.length === 0,
    failures.length ? failures.slice(0, 3).join("; ") : `targets: ${[...kinds].join(", ") || "none"}`
  );
}

const DOC_STEPS = {
  async "clean.docx"(cdp) {
    // Settings tab renders every rule; export -> import round trip.
    await cdp.eval(`document.querySelector('[data-testid="tab-settings"]').click()`);
    await sleep(500);
    const switches = await cdp.eval(`document.querySelectorAll('input[role="switch"]').length`);
    const rules = await state(cdp, `Object.keys(s.config.rules).length`);
    check("settings tab shows a switch for every rule", switches >= rules, `${switches} switches, ${rules} rules`);
    await capturePane(cdp, path.join(SHOTS, "clean-settings.png"));
    // Language: Italian re-renders the panel at once; back to automatic (Word's language) afterwards.
    const lang = await cdp.eval(
      `(async () => { const c = ${T}.controller; const auto = c.getState().autoLang; c.setLanguage("it"); await new Promise((r) => setTimeout(r, 300));` +
        ` const tab = document.querySelector('[data-testid="tab-settings"]').textContent; const html = document.documentElement.lang;` +
        ` c.setLanguage("auto"); await new Promise((r) => setTimeout(r, 300));` +
        ` return { auto, tab, html, back: document.querySelector('[data-testid="tab-settings"]').textContent }; })()`
    );
    check(
      "language: Italian translates the panel, automatic follows Word",
      lang.tab === "Impostazioni" && lang.html === "it" && lang.back === (lang.auto === "it" ? "Impostazioni" : "Settings"),
      `Word/system language -> ${lang.auto}`
    );
    await cdp.eval(`document.querySelector('[data-testid="tab-issues"]').click()`);
    const same = await cdp.eval(
      `(() => { const c = ${T}.controller; const before = JSON.stringify(c.getState().config); c.importConfigJson(c.exportConfigJson()); return before === JSON.stringify(c.getState().config); })()`
    );
    check("configuration export -> import round trip", same);
  },

  async "headings.docx"(cdp, first, docPath) {
    const A = first.issues.find((i) => i.ruleId === "heading-skipped-level");
    const B = first.issues.find((i) => i.ruleId === "heading-fake");

    await navigate(cdp, A);
    const shot = captureWordWindow(docPath, path.join(SHOTS, "headings-word.png"));
    if (shot !== "ok") console.log(`  (Word window capture: ${shot})`);

    // 1. A paragraph is inserted above everything: uniqueLocalId finds the paragraph directly ...
    await cdp.eval(`${T}.insertParagraphAtStart("Paragraph inserted by the end-to-end test.")`);
    let n = await navigate(cdp, A);
    check("after an insertion: jump by uniqueLocalId", n.res.status === "ok" && selectionMatches(A.target, n.sel), n.res.status);
    // ... and without it (WordApi < 1.6) the index + text fallback reports "moved" and still selects it.
    await setCaps(cdp, { uniqueLocalId: false });
    n = await navigate(cdp, A);
    check("after an insertion: index + text fallback reports 'moved'", n.res.status === "moved" && selectionMatches(A.target, n.sel), n.res.message?.key);
    n = await navigate(cdp, A);
    check("second click uses the updated position", n.res.status === "ok" && selectionMatches(A.target, n.sel), n.res.status);

    // 2. The paragraph is edited.
    const aIndex = A.target.paragraphIndex + 1;
    check("inserted paragraph shifted the target by one", norm(await paragraphText(cdp, aIndex)) === norm(A.target.text));
    await cdp.eval(`${T}.appendToParagraph(${aIndex}, " (edited)")`);
    await setCaps(cdp, { uniqueLocalId: true });
    n = await navigate(cdp, A);
    check("edited paragraph: found by id, reported as 'edited'", n.res.status === "edited" && norm(n.sel) === norm(A.target.text + " (edited)"), n.res.status);
    await setCaps(cdp, { uniqueLocalId: false });
    n = await navigate(cdp, A);
    check("edited paragraph without id: reported as not found", n.res.status === "notFound", n.res.status);
    await setCaps(cdp, { uniqueLocalId: true });

    // 3. A paragraph is deleted.
    const bIndex = B.target.paragraphIndex + 1;
    check("paragraph to delete is the expected one", norm(await paragraphText(cdp, bIndex)) === norm(B.target.text));
    await cdp.eval(`${T}.deleteParagraph(${bIndex})`);
    n = await navigate(cdp, B);
    check("deleted paragraph: reported as not found", n.res.status === "notFound", n.res.status);
    // Notices are message descriptors ({ key, params }) rendered in the pane's language.
    const notice = await state(cdp, `s.notice && s.notice.text && s.notice.text.key`);
    check("the pane shows a 're-run' notice", notice === "navNotFound", notice);

    // 4. Re-run picks up the edits.
    const second = await runCheck(cdp);
    const keyOf = (i) => `${i.ruleId}|${norm(i.target.text)}`;
    const keys = second.issues.map(keyOf);
    check(
      "re-run reflects the edits",
      second.issues.length === first.issues.length - 1 && !keys.includes(keyOf(B)) && keys.includes(`${A.ruleId}|${norm(A.target.text + " (edited)")}`),
      `${first.issues.length} -> ${second.issues.length} issues`
    );
    const unchanged = first.issues.filter((i) => i !== A && i !== B).map((i) => i.id);
    const stable = unchanged.filter((id) => second.issues.some((i) => i.id === id)).length;
    check("ids of untouched issues are unchanged (ignore list survives edits)", stable === unchanged.length, `${stable}/${unchanged.length}`);

    // 5. Automatic re-check after a change (WordApi 1.6 paragraph events).
    if (await state(cdp, `s.caps.paragraphEvents`)) {
      await updateConfig(cdp, `(cfg) => { cfg.autoRecheck = true; }`);
      await sleep(800);
      const before = await state(cdp, `s.result.finishedAt`);
      await cdp.eval(`${T}.insertParagraphAtStart("Another paragraph.")`);
      const t0 = Date.now();
      let ok = false;
      try {
        await waitFor(cdp, `s.result && s.result.finishedAt > ${before} && s.result.auto && !s.running`, 20000, "the automatic re-check");
        ok = true;
      } catch {
        /* reported below */
      }
      const count = await state(cdp, `s.result.paragraphCount`);
      check("auto re-check runs after an edit (debounced)", ok && count === second.paragraphCount + 1, `${Date.now() - t0} ms, ${count} paragraphs`);
      await updateConfig(cdp, `(cfg) => { cfg.autoRecheck = false; }`);
    } else {
      check("auto re-check (skipped: paragraph events need WordApi 1.6)", true);
    }
  },

  async "captions.docx"(cdp, first) {
    const manual = first.issues.find((i) => i.ruleId === "caption-manual-number");
    if (manual) {
      const { sel } = await navigate(cdp, manual);
      check("typed number: only the number text is selected", norm(sel) === norm(manual.target.highlightText), `"${norm(sel)}"`);
    }
    const kinds = new Set(first.issues.map((i) => i.target.kind));
    check("figure and table targets are covered", kinds.has("figure") && kinds.has("table"), [...kinds].join(", "));

    // Switching a check off updates the list at once, from the last check (no new run).
    const missing = `({ at: s.result.finishedAt, n: s.result.issues.filter((i) => i.ruleId === "caption-missing").length })`;
    const before = await state(cdp, missing);
    await updateConfig(cdp, `(cfg) => { cfg.rules["caption-missing"].enabled = false; }`);
    const off = await state(cdp, missing);
    await updateConfig(cdp, `(cfg) => { cfg.rules["caption-missing"].enabled = true; }`);
    const on = await state(cdp, missing);
    check(
      "switching a check off updates the issues at once (no new check)",
      before.n > 0 && off.n === 0 && on.n === before.n && off.at === before.at && on.at === before.at,
      `${before.n} -> ${off.n} -> ${on.n} issues`
    );
  },

  async "styles.docx"(cdp, first, docPath) {
    // Settings and ignored issues are stored in the document and survive save + reopen.
    const ignoredIssue = first.issues[0];
    await cdp.eval(
      `(() => { const c = ${T}.controller; return c.setIgnored(c.getState().result.issues.find((i) => i.id === ${JSON.stringify(ignoredIssue.id)}), true); })()`
    );
    await updateConfig(cdp, `(cfg) => { cfg.rules["empty-paragraphs"].options.maxConsecutive = 5; }`);
    check("settings saved in the document", await state(cdp, `s.configFromDocument`));
    check("document saved", withDoc(docPath, "$d.Save(); 'saved'") === "saved");
    cdp.close();
    await closeWord(docPath);

    const again = await openPane(docPath);
    try {
      const st = await state(again, `({ fromDoc: s.configFromDocument, max: s.config.rules["empty-paragraphs"].options.maxConsecutive, ignored: s.ignored })`);
      check("after reopening: settings loaded from the document", st.fromDoc && st.max === 5, `maxConsecutive ${st.max}`);
      check("after reopening: ignored issue remembered", st.ignored.includes(ignoredIssue.id));
      const r = await runCheck(again);
      check("after reopening: ignored issue has the same id in a new session", r.issues.some((i) => i.id === ignoredIssue.id));
      check("changed option applied (no empty-paragraph issue with limit 5)", !r.issues.some((i) => i.ruleId === "empty-paragraphs"));
      await again.eval(`${T}.controller.resetConfig()`);
      const reset = await state(again, `({ fromDoc: s.configFromDocument, max: s.config.rules["empty-paragraphs"].options.maxConsecutive })`);
      check("reset to defaults", !reset.fromDoc && reset.max === 1);
    } finally {
      again.close();
    }
    return "closed";
  },

  async "long-thesis.docx"(cdp, first, docPath) {
    return timeLongDocument(cdp, first, docPath);
  },
  async "heavy-thesis.docx"(cdp, first, docPath) {
    const mb = (fs.statSync(docPath).size / 1048576).toFixed(0);
    console.log(`  (document file size: ${mb} MB)`);
    return timeLongDocument(cdp, first, docPath);
  },
};

async function timeLongDocument(cdp, first, docPath) {
  const runs = [first];
  for (let i = 0; i < 2; i++) runs.push(await runCheck(cdp));
  const sorted = [...runs].sort((a, b) => a.totalMs - b.totalMs);
  const median = sorted[1];
  let pages = NaN;
  try {
    pages = Number(withDoc(docPath, "$d.ComputeStatistics(2)"));
  } catch {
    /* statistics are informative only */
  }
  perf[current] = { pages, paragraphs: median.paragraphCount, runsMs: runs.map((r) => r.totalMs), median: median.timings };
  const t = median.timings;
  check(
    `full check of a ${pages}-page document under ${PERF_LIMIT_MS / 1000} s`,
    median.totalMs < PERF_LIMIT_MS,
    `median ${median.totalMs} ms of ${runs.map((r) => r.totalMs).join("/")}; ${median.paragraphCount} paragraphs; ` +
      Object.entries(t)
        .map(([k, v]) => `${k} ${typeof v === "number" ? Math.round(v) : v}`)
        .join(", ")
  );
  check("long document has 100+ pages", pages >= 100, String(pages));
  check("document XML read from the .docx file (pictures skipped)", t.xmlSource === "file", t.xmlSource);

  const sigFile = JSON.stringify(await cdp.eval(`${T}.signatures()`));
  // Without WordApi 1.6 every paragraph's text and style are loaded instead of body.text: same issues.
  await setCaps(cdp, { uniqueLocalId: false });
  try {
    const viaParagraphs = await runCheck(cdp);
    const same = JSON.stringify(await cdp.eval(`${T}.signatures()`)) === sigFile;
    perf[current].paragraphLoadMs = viaParagraphs.totalMs;
    check(
      "per-paragraph load (hosts without WordApi 1.6) finds the same issues",
      same && viaParagraphs.timings.textSource === "paragraphs",
      `${viaParagraphs.totalMs} ms (paragraphs ${viaParagraphs.timings.paragraphsMs} ms) vs ${median.totalMs} ms via body.text`
    );
  } finally {
    await setCaps(cdp, { uniqueLocalId: true });
  }

  // Fallback used when the file can't be read (older hosts): body.getOoxml() must give the same issues.
  await setCaps(cdp, { docxFile: false });
  try {
    const viaOoxml = await runCheck(cdp);
    const same = JSON.stringify(await cdp.eval(`${T}.signatures()`)) === sigFile;
    perf[current].ooxmlFallbackMs = viaOoxml.totalMs;
    check(
      "getOoxml fallback finds the same issues",
      same && viaOoxml.timings.xmlSource === "ooxml",
      `${viaOoxml.totalMs} ms via getOoxml (${(viaOoxml.timings.xmlTransferred / 1e6).toFixed(1)} M chars) vs ${median.totalMs} ms via file (${(
        t.xmlTransferred / 1e6
      ).toFixed(1)} MB read)`
    );
  } finally {
    await setCaps(cdp, { docxFile: true });
  }
}

async function testDoc(doc, addinId, version) {
  current = doc;
  console.log(`\n${doc}`);
  const docPath = path.join(OUT_DOCS, doc);
  await embedTaskpane(sourceOf(doc), docPath, addinId, version);
  const cdp = await openPane(docPath);
  let closed = false;
  try {
    if (doc === DOCS[0]) {
      const caps = await state(cdp, `s.caps`);
      check("Word API support detected", caps.wordApi13, Object.entries(caps).map(([k, v]) => `${k}=${v}`).join(" "));
    }
    const opened = await waitFor(cdp, `s.result !== null && !s.running`, 60000, "the check that starts with the panel").then(
      () => true,
      () => false
    );
    check("the check runs by itself when the panel opens", opened);
    const first = await runCheck(cdp);
    if (!check("check completed", first, first ? `${first.totalMs} ms, ${first.paragraphCount} paragraphs` : "no result")) return;
    check("Word and document XML paragraphs line up (no notes)", first.notes.length === 0, first.notes.join(" "));
    check("paragraph texts taken from body.text (one string, not one property per paragraph)", first.timings.textSource === "body", first.timings.textSource);
    compareSignatures(await cdp.eval(`${T}.signatures()`), EXPECTED[doc]);
    await sleep(400); // let React render the finished state before the screenshot
    await capturePane(cdp, path.join(SHOTS, doc.replace(/\.docx$/, "") + "-issues.png"));
    await checkNavigationForAll(cdp, first.issues);
    if (DOC_STEPS[doc]) closed = (await DOC_STEPS[doc](cdp, first, docPath)) === "closed";
  } catch (e) {
    check("no unexpected error", false, e.message);
  } finally {
    cdp.close();
    if (!closed || wordRunning()) await closeWord(docPath).catch((e) => check("Word closed", false, e.message));
  }
}

/* ------------------------------------------------------------------- main */

async function main() {
  if (process.platform !== "win32") throw new Error("The end-to-end test needs Word desktop on Windows.");
  if (!fs.existsSync(WINWORD)) throw new Error(`Word not found at ${WINWORD}`);
  if (wordRunning()) {
    console.error("Word is running. Save your work and close all Word windows first:\nthe test starts its own Word with debugging enabled for the task pane.");
    process.exit(2);
  }
  if (await debugPortOpen()) throw new Error(`Port ${DEBUG_PORT} is in use by another program.`);
  if (!NO_BUILD) execSync("npx webpack --mode development", { cwd: ROOT, stdio: "inherit" });
  if (HEAVY && !fs.existsSync(path.join(HEAVY_SRC, "heavy-thesis.docx"))) {
    execSync(`node scripts/make-test-docs.mjs --heavy "${HEAVY_SRC}"`, { cwd: ROOT, stdio: "inherit" });
  }

  fs.mkdirSync(OUT_DOCS, { recursive: true });
  fs.mkdirSync(SHOTS, { recursive: true });
  const dist = path.join(ROOT, "dist");
  const manifest = path.join(dist, "manifest.xml");
  if (!fs.readFileSync(manifest, "utf8").includes("https://localhost:3000/")) {
    throw new Error("dist/ holds a production build; run without --no-build (or npm run build:dev).");
  }
  const server = await serveStatic(dist, PORT, await ensureCerts(path.join(E2E, "certs"))).catch((e) => {
    throw new Error(e.code === "EADDRINUSE" ? `Port ${PORT} is in use (stop \`npm start\` / the dev server first).` : e.message);
  });
  const id = manifestId(manifest);
  const version = manifestVersion(manifest);
  const previous = registeredManifest(id);
  registerAddin(id, manifest);
  const restore = () => (previous ? registerAddin(id, previous) : unregisterAddin(id));
  process.on("SIGINT", () => {
    restore();
    process.exit(130);
  });

  const t0 = Date.now();
  try {
    for (const doc of DOCS) await testDoc(doc, id, version);
  } finally {
    restore();
    server.close();
  }

  const failed = results.filter((r) => !r.ok);
  fs.writeFileSync(path.join(E2E, "report.json"), JSON.stringify({ date: new Date().toISOString(), results, perf }, null, 2));
  console.log(`\n${results.length - failed.length} passed, ${failed.length} failed in ${Math.round((Date.now() - t0) / 1000)} s`);
  console.log(`Report: ${path.join(E2E, "report.json")}\nScreenshots: ${SHOTS}`);
  process.exit(failed.length ? 1 : 0);
}

main().catch((e) => {
  console.error("\nE2E aborted: " + e.message);
  process.exit(1);
});

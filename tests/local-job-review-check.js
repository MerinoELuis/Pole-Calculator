"use strict";

const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { isDeepStrictEqual } = require("node:util");
const { pathToFileURL } = require("node:url");
const { chromium } = require("@playwright/test");

const root = path.resolve(__dirname, "..");

function parseArgs(argv) {
  const options = {};
  const positional = [];
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    if (arg === "--capture-candidate") {
      options.captureCandidate = true;
      continue;
    }
    if (!["--excel", "--calculator", "--out", "--baseline"].includes(arg)) {
      if (arg.startsWith("--")) throw new Error(`Unknown argument: ${arg}`);
      positional.push(arg);
      continue;
    }
    const value = argv[index + 1];
    if (!value || value.startsWith("--")) throw new Error(`Missing value for ${arg}`);
    options[arg.slice(2)] = path.resolve(value);
    index += 1;
  }
  options.excel ||= positional[0] ? path.resolve(positional[0]) : "";
  options.calculator ||= positional[1] ? path.resolve(positional[1]) : "";
  options.out ||= positional[2] ? path.resolve(positional[2]) : "";
  if (!options.excel || !options.calculator) {
    throw new Error("Usage: npm run test:job-local -- <workbook.xlsx> <Pole_Calculator.json> [report-directory]");
  }
  return options;
}

function assertOutsideRepository(filename, label) {
  const relative = path.relative(root, filename);
  const insideRepository = relative === "" || (
    !path.isAbsolute(relative)
    && relative !== ".."
    && !relative.startsWith(`..${path.sep}`)
  );
  if (insideRepository) {
    throw new Error(`${label} must stay outside the Git repository so job data is never staged.`);
  }
}

function median(values) {
  if (!values.length) return null;
  const sorted = [...values].sort((left, right) => left - right);
  const middle = Math.floor(sorted.length / 2);
  const value = sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
  return Number(value.toFixed(1));
}

async function loadApp(browser, sourceKind, sourcePath) {
  const context = await browser.newContext();
  const page = await context.newPage();
  const pageErrors = [];
  page.on("pageerror", error => pageErrors.push(error.message));
  await page.goto(pathToFileURL(path.join(root, "index.html")).href);

  if (sourceKind === "excel") {
    await page.locator("#excelFileInput").setInputFiles(sourcePath);
    await page.waitForFunction(() => {
      const state = window.AppStore?.getState();
      return state?.excelReviewSource?.collection?.rows?.length > 0
        && window.ExcelReview?.getReviewState()?.results?.length > 0;
    }, null, { timeout: 120_000 });
  } else {
    const contents = fs.readFileSync(sourcePath, "utf8").replace(/^\uFEFF/, "");
    await page.evaluate(async payload => {
      await window.ExcelImport.importJsonFile({
        name: "local-test-calculator.json",
        text: async () => payload
      });
      window.Calculations.recalculateAll();
      window.ExcelReview.runReview();
    }, contents);
  }

  await page.locator('[data-view-tab="excelReview"]').click();
  await page.waitForFunction(() => document.querySelectorAll("details[data-review-result-pole]").length > 0);
  if (pageErrors.length) throw new Error(`Browser error while loading ${sourceKind}: ${pageErrors[0]}`);
  return { context, page };
}

async function summarize(page) {
  return page.evaluate(() => {
    const state = window.AppStore.getState();
    const review = window.ExcelReview.getReviewState();
    const checks = [
      ...(review.globalChecks || []),
      ...(review.results || []).flatMap(result => result.checks || [])
    ];
    const counts = {};
    for (const item of checks) counts[item.status] = (counts[item.status] || 0) + 1;
    const codes = {};
    for (const item of checks) codes[item.code] = (codes[item.code] || 0) + 1;
    return {
      poles: Object.keys(state.poles || {}).length,
      spans: Object.keys(state.spans || {}).length,
      collectionRows: state.excelReviewSource?.collection?.rows?.length || 0,
      sourceRowCounts: Object.fromEntries(Object.entries(state.excelReviewSource || {})
        .map(([name, sheet]) => [name, Array.isArray(sheet?.rows) ? sheet.rows.length : 0])),
      collectionIds: (state.excelReviewSource?.collection?.rows || [])
        .map(row => String(row.Id ?? row.id ?? "").trim())
        .filter(Boolean)
        .sort((left, right) => left.localeCompare(right, undefined, { numeric: true })),
      spanWireIds: (state.excelReviewSource?.spanWires?.rows || []).map(row => JSON.stringify([
        row.Id ?? "", row["Span Id"] ?? "", row["Wire Id"] ?? ""
      ])),
      reviewCards: review.results.length,
      checkStatuses: counts,
      checkCodes: codes,
      renderedCards: document.querySelectorAll("details[data-review-result-pole]").length
    };
  });
}

function compareRows(left, right) {
  const remaining = new Map();
  for (const key of right) remaining.set(key, (remaining.get(key) || 0) + 1);
  let onlyLeft = 0;
  for (const key of left) {
    const count = remaining.get(key) || 0;
    if (!count) onlyLeft += 1;
    else remaining.set(key, count - 1);
  }
  return { onlyWorkbook: onlyLeft, onlyCalculator: [...remaining.values()].reduce((sum, count) => sum + count, 0) };
}

async function measureReviewActions(page) {
  const allWarnings = await page.evaluate(async () => {
    const button = document.querySelector("#ignoreHoaWarningsBtn");
    if (!button || button.disabled) return [];
    const times = [];
    // Two clicks exercise Ignore all and Restore all. Repeat to capture a
    // small, stable median while leaving this disposable browser context alone.
    for (let index = 0; index < 4; index += 1) {
      const before = window.ExcelReview.warningControlState("HOA").allIgnored;
      const startedAt = performance.now();
      button.click();
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      if (window.ExcelReview.warningControlState("HOA").allIgnored === before) {
        throw new Error("Ignore/Restore all did not toggle HOA warnings.");
      }
      times.push(Number((performance.now() - startedAt).toFixed(1)));
    }
    return times;
  });

  const oneFinding = await page.evaluate(async () => {
    const first = document.querySelector("[data-review-ignore-key]");
    if (!first) return [];
    const key = first.dataset.reviewIgnoreKey;
    const initialValue = first.dataset.reviewIgnoreValue;
    const oppositeValue = initialValue === "true" ? "false" : "true";
    const times = [];
    for (const expected of [initialValue, oppositeValue]) {
      const button = [...document.querySelectorAll("[data-review-ignore-key]")]
        .find(item => item.dataset.reviewIgnoreKey === key && item.dataset.reviewIgnoreValue === expected);
      if (!button) break;
      const startedAt = performance.now();
      button.click();
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      const updated = [...document.querySelectorAll("[data-review-ignore-key]")]
        .find(item => item.dataset.reviewIgnoreKey === key);
      if (!updated || updated.dataset.reviewIgnoreValue === expected) {
        throw new Error("Ignore/Restore did not toggle the selected finding.");
      }
      times.push(Number((performance.now() - startedAt).toFixed(1)));
    }
    return times;
  });

  return {
    ignoreRestoreAllMs: allWarnings,
    ignoreRestoreAllMedianMs: median(allWarnings),
    oneFindingToggleMs: oneFinding,
    oneFindingMedianMs: median(oneFinding)
  };
}

async function main() {
  const options = parseArgs(process.argv.slice(2));
  for (const [label, filename] of [["Excel input", options.excel], ["Calculator input", options.calculator]]) {
    assertOutsideRepository(filename, label);
    if (!fs.existsSync(filename)) throw new Error(`${label} file does not exist.`);
  }
  if (options.baseline) {
    assertOutsideRepository(options.baseline, "Baseline");
    if (!fs.existsSync(options.baseline)) throw new Error("Baseline file does not exist.");
  }

  const calculator = JSON.parse(fs.readFileSync(options.calculator, "utf8").replace(/^\uFEFF/, ""));
  const savedState = calculator.state || calculator;
  if (!savedState.poles || !savedState.spans || !savedState.excelReviewSource) {
    throw new Error("Calculator JSON is missing poles, spans, or the preserved Excel Review source.");
  }

  const outputRoot = path.resolve(options.out || path.join(
    process.env.LOCALAPPDATA || os.tmpdir(),
    "PoleCalculator",
    "LocalJobTests"
  ));
  assertOutsideRepository(outputRoot, "Report output");
  fs.mkdirSync(outputRoot, { recursive: true });

  const browser = await chromium.launch({ headless: true });
  const report = {
    generatedAt: new Date().toISOString(),
    appVersion: "",
    inputs: { excelProvided: true, calculatorJsonProvided: true },
    savedCalculatorCounts: {
      poles: Object.keys(savedState.poles).length,
      spans: Object.keys(savedState.spans).length,
      collectionRows: savedState.excelReviewSource.collection?.rows?.length || 0
    },
    runs: {}
  };

  try {
    for (const [kind, filename] of [["rawExcel", options.excel], ["savedCalculator", options.calculator]]) {
      const { context, page } = await loadApp(browser, kind === "rawExcel" ? "excel" : "calculator", filename);
      report.appVersion ||= await page.locator("#deploymentVersion").textContent().catch(() => "");
      if (kind === "rawExcel" && options.captureCandidate) {
        const payload = await page.evaluate(() => {
          window.Calculations.recalculateAll();
          const state = window.AppStore.getState();
          return {
            app: "pole-calculator",
            exportedAt: new Date().toISOString(),
            version: state.version,
            sourceFile: state.importedFileName || "",
            state
          };
        });
        const candidateName = `candidate-Pole_Calculator-${Date.now()}.json`;
        fs.writeFileSync(path.join(outputRoot, candidateName), `${JSON.stringify(payload, null, 2)}\n`, { flag: "wx" });
        report.candidateCalculatorFile = candidateName;
      }
      const summary = await summarize(page);
      if (!summary.collectionRows || !summary.reviewCards || summary.renderedCards !== summary.reviewCards) {
        throw new Error(`${kind}: Collection or rendered Excel Review cards are incomplete.`);
      }
      report.runs[kind] = {
        summary: {
          poles: summary.poles,
          spans: summary.spans,
          collectionRows: summary.collectionRows,
          sourceRowCounts: summary.sourceRowCounts,
          reviewCards: summary.reviewCards,
          checkStatuses: summary.checkStatuses,
          checkCodes: summary.checkCodes,
          renderedCards: summary.renderedCards
        },
        reviewActions: await measureReviewActions(page)
      };
      report.runs[kind].collectionIds = summary.collectionIds;
      report.runs[kind].spanWireIds = summary.spanWireIds;
      await context.close();
    }
  } finally {
    await browser.close();
  }

  const excelRun = report.runs.rawExcel;
  const savedRun = report.runs.savedCalculator;
  const excelIds = excelRun.collectionIds;
  const savedIds = savedRun.collectionIds;
  report.sourceComparison = {
    sameCollectionPoleIds: excelIds.length === savedIds.length
      && excelIds.every((poleId, index) => poleId === savedIds[index]),
    sameCollectionRowCount: excelRun.summary.collectionRows === savedRun.summary.collectionRows,
    spanWireIdentityDifferences: compareRows(excelRun.spanWireIds, savedRun.spanWireIds)
  };
  delete excelRun.collectionIds;
  delete savedRun.collectionIds;
  delete excelRun.spanWireIds;
  delete savedRun.spanWireIds;

  if (options.baseline) {
    const baseline = JSON.parse(fs.readFileSync(options.baseline, "utf8").replace(/^\uFEFF/, ""));
    const changedRuns = ["rawExcel", "savedCalculator"].filter(kind =>
      !isDeepStrictEqual(report.runs[kind].summary, baseline.runs?.[kind]?.summary)
    );
    report.baselineComparison = { matches: changedRuns.length === 0, changedRuns };
  }

  const outputPath = path.join(outputRoot, `review-run-${Date.now()}.json`);
  fs.writeFileSync(outputPath, `${JSON.stringify(report, null, 2)}\n`, { flag: "wx" });
  console.log(JSON.stringify({ reportPath: outputPath, ...report.sourceComparison, runs: report.runs }, null, 2));
  if (!report.sourceComparison.sameCollectionPoleIds) {
    console.error("The workbook and calculator JSON do not contain the same Collection pole IDs.");
    process.exitCode = 1;
  }
  if (report.baselineComparison && !report.baselineComparison.matches) {
    console.error("Excel Review summaries differ from the supplied private baseline.");
    process.exitCode = 1;
  }
}

main().catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});

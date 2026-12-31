const { test, expect } = require("@playwright/test");
const fixture = require("../fixtures/compact-normal-state.json");

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => {
    window.writes = [];
    Object.defineProperty(window, "indexedDB", { value: undefined });
    window.showOpenFilePicker = async () => {
      const { name, data } = window.nextFile;
      let content = data;
      window.editDisk = edit => {
        const job = JSON.parse(content);
        edit(job);
        content = JSON.stringify(job);
      };
      window.diskJob = () => JSON.parse(content);
      let next = "";
      return [{
        name,
        queryPermission: async () => "granted",
        getFile: async () => new File([content], name),
        createWritable: async () => ({
          async write(value) {
            next = value;
            const { state } = JSON.parse(value);
            window.writes.push({ name, job: state.jobName, poles: Object.keys(state.poles),
              hoa: Object.values(state.spanSides).find(side => side.poleId === "P1")?.proposedHOA });
            if (window.delay) await new Promise(resolve => { window.finishWrite = resolve; });
          },
          async close() { content = next; },
          async abort() {}
        })
      }];
    };
    window.showSaveFilePicker = async () => { throw new Error("Unexpected save picker"); };
  });
  await page.goto("/");
});

async function open(page, name, data = JSON.stringify({ app: "pole-calculator", state: { ...fixture, jobName: name } })) {
  await page.evaluate(file => { window.nextFile = file; }, { name, data });
  await page.click("#loadLocalBtn");
}

async function load(page, name) {
  await open(page, name);
  await expect(page.locator("#jobNameInput")).toHaveValue(name);
}

async function csv(page, input, content) {
  await page.setInputFiles(input, { name: "data.csv", mimeType: "text/csv", buffer: Buffer.from(content) });
  await expect(page.locator(input)).toHaveValue("");
}

test("failed JSON loads preserve the current model, save destination and clean status", async ({ page }) => {
  await load(page, "A");
  for (const data of ["{", '{"poles":[],"spans":[]}', '{"app":"other","poles":{},"spans":{}}']) {
    await open(page, "B", data);
    await expect(page.locator("#jobNameInput")).toHaveValue("A");
    await expect(page.locator("#saveLocalBtn")).toHaveText("Save");
    await page.click("#saveLocalBtn");
  }
  expect(await page.evaluate(() => writes.map(w => [w.name, w.job]))).toEqual([["A", "A"], ["A", "A"], ["A", "A"]]);
});

test("Load starts a fresh history and drafts use native undo", async ({ page }) => {
  await load(page, "A");
  await load(page, "B");
  await page.keyboard.press("Control+z");
  await expect(page.locator("#jobNameInput")).toHaveValue("B");
  const name = page.locator("#jobNameInput");
  await name.press("End");
  await name.pressSequentially("x");
  await name.press("Control+z");
  await expect(name).toHaveValue("B");
  await page.click("#saveLocalBtn");
  expect(await page.evaluate(() => writes[0])).toMatchObject({ job: "B", name: "B" });
});

test("Ctrl+S commits the active height and a slow write keeps later edits dirty", async ({ page }) => {
  await load(page, "A");
  const hoa = page.locator('[data-field="proposedHOA"]:visible').first();
  await expect(hoa).toHaveAccessibleName(/proposed HOA.*P1/i);
  await hoa.fill("21'");
  await page.evaluate(() => { window.delay = true; });
  await hoa.press("Control+s");
  await page.waitForFunction(() => window.finishWrite !== undefined);
  expect(await page.evaluate(() => writes[0].hoa)).toBe("21'");
  await page.fill("#jobNameInput", "later");
  await page.press("#jobNameInput", "Enter");
  await page.evaluate(() => window.finishWrite());
  await expect(page.locator("#saveLocalBtn")).toHaveText("Save *");
  await page.evaluate(() => { window.delay = false; });
  await page.click("#saveLocalBtn");
  expect(await page.evaluate(() => writes[1].job)).toBe("later");
});

test("invalid raw imports and failed updates cannot replace a saved job", async ({ page }) => {
  await load(page, "A");
  for (const input of ["#excelFileInput", "#updateExcelFileInput"]) {
    await csv(page, input, "Id,Sequence\n,001");
    await expect(page.locator("#jobNameInput")).toHaveValue("A");
    await expect(page.locator("#saveLocalBtn")).toHaveText("Save");
  }
  await page.evaluate(() => {
    const run = ExcelReview.runReview;
    ExcelReview.runReview = () => { ExcelReview.runReview = run; throw new Error("Synthetic review failure"); };
  });
  await csv(page, "#updateExcelFileInput", "Id,Sequence\nP1,001");
  await page.click("#saveLocalBtn");
  expect(await page.evaluate(() => writes[0])).toMatchObject({ job: "A", name: "A", poles: ["P1", "P2"] });
  await page.keyboard.press("Control+z");
  await expect(page.locator("#jobNameInput")).toHaveValue("A");
});

test("CSV by keyboard, zero-overlap confirmation, undo and redo restore review", async ({ page }) => {
  const picker = page.waitForEvent("filechooser");
  await page.press("#importExcelBtn", "Enter");
  await (await picker).setFiles({ name: "job.csv", mimeType: "text/csv",
    buffer: Buffer.from("Id,Sequence,Notes\nP1,001,\"example, one\"\nP2,002,two") });
  await expect(page.locator("#jobNameInput")).toHaveValue("job");
  await page.setInputFiles("#updateExcelFileInput", { name: "other.csv", mimeType: "text/csv",
    buffer: Buffer.from("Id,Sequence\nZ3,003") });
  await page.click("[data-dialog-cancel]");
  await expect(page.locator("#updateExcelFileInput")).toHaveValue("");
  expect(await page.evaluate(() => Object.keys(AppStore.getState().poles))).toEqual(["P1", "P2"]);
  await page.keyboard.press("Control+z");
  await page.click('[data-view-tab="excelReview"]');
  await expect(page.locator("[data-review-result-pole]")).toHaveCount(0);
  await page.keyboard.press("Control+y");
  await page.click('[data-view-tab="excelReview"]');
  await expect(page.locator("[data-review-result-pole]")).toHaveCount(2);
});

test("an intentional extension keeps the original destination and is undoable", async ({ page }) => {
  await load(page, "A");
  await page.setInputFiles("#updateExcelFileInput", { name: "other.csv", mimeType: "text/csv",
    buffer: Buffer.from("Id,Sequence\nZ3,003") });
  await page.getByRole("button", { name: "Combine jobs" }).click();
  await expect(page.locator("#updateExcelFileInput")).toHaveValue("");
  await page.click("#saveLocalBtn");
  const saved = await page.evaluate(() => writes[0]);
  expect(saved.name).toBe("A");
  expect(saved.poles.sort()).toEqual(["P1", "P2", "Z3"]);
  await page.keyboard.press("Control+z");
  expect(await page.evaluate(() => Object.keys(AppStore.getState().poles))).toEqual(["P1", "P2"]);
});

test("Auto Proposed rolls back model, history and dirty flag on errors", async ({ page }) => {
  await load(page, "A");
  await page.evaluate(() => {
    Calculations.autoCalculateMovements = async () => {
      AppStore.resetState();
      throw new Error("Synthetic solver failure");
    };
  });
  await page.click("#autoCalculateBtn");
  await expect(page.getByText(/Synthetic solver failure/)).toBeVisible();
  await expect(page.locator("#saveLocalBtn")).toHaveText("Save");
  await page.keyboard.press("Control+z");
  await expect(page.locator("#saveLocalBtn")).toHaveText("Save");
  await page.click("#saveLocalBtn");
  expect(await page.evaluate(() => writes[0])).toMatchObject({ job: "A", poles: ["P1", "P2"] });
});

test("version history stays beside Auto Proposed and opens the history action", async ({ page }) => {
  await load(page, "A");
  const history = page.getByRole("button", { name: "Version history" });
  await page.keyboard.press("Escape");
  for (const width of [1440, 390]) {
    await page.setViewportSize({ width, height: 900 });
    const robot = await page.locator("#autoCalculateBtn").boundingBox();
    const clock = await history.boundingBox();
    expect(clock.x).toBeGreaterThanOrEqual(robot.x + robot.width);
    expect(clock.y).toBeCloseTo(robot.y, 0);
  }
  await history.click({ timeout: 3000 });
  await expect(page.getByText(/no earlier versions of this job/)).toBeVisible();
});

test("a new O-Calc run on disk is applied on focus and survives autosave", async ({ page }) => {
  const state = require("../fixtures/one-file-job-state.json");
  await open(page, "Test_Pole_Calculator.json", JSON.stringify({ app: "pole-calculator", state }));
  await expect(page.locator("#jobNameInput")).toHaveValue(state.jobName);
  await page.click("#saveLocalBtn");
  await expect.poll(() => page.evaluate(() => diskJob().fileVersion)).toBe(2);
  await expect(page.locator("#saveLocalBtn")).toHaveText("Save");
  await page.evaluate(() => {
    editDisk(job => {
      job.ocalc.poles.P1 = {
        runId: "new-run", writtenAt: new Date().toISOString(),
        spans: [{ To: "P2", Kind: "F", Available: true, MsFeet: 17.5 }]
      };
    });
    window.dispatchEvent(new Event("focus"));
  });
  await expect.poll(() => page.evaluate(() => diskJob().state.ocalcApplied?.runs.P1)).toBe("new-run");
  const saved = await page.evaluate(() => diskJob());
  expect(saved.ocalc.poles.P1.runId).toBe("new-run");
  expect(Object.values(saved.state.spanSides).find(side => side.poleId === "P1").ocalcMS).toBe("17.5");
});

test("an imported Make Ready row can start a manual fiber assignment", async ({ page }) => {
  const state = { ...fixture, jobName: "A", excelReviewSource: {
    collection: { headers: ["Id"], rows: [{ Id: "P1" }, { Id: "P2" }] }
  } };
  const poleId = "P1-1234567890 STEEL PCO";
  await open(page, "A", JSON.stringify({ state }).replaceAll("P1", poleId));
  await expect(page.locator("#jobNameInput")).toHaveValue("A");
  await page.click('[data-view-tab="fiber"]');
  const pole = page.locator(".fiber-pole-cell strong").filter({ hasText: poleId });
  await expect(pole).toHaveText(poleId);
  expect(await pole.evaluate(label => label.getClientRects().length)).toBe(1);
  const actions = page.locator(".fiber-add-cell").first();
  await expect(actions.locator("button")).toHaveText(["+"]);
  await actions.locator("button").click();
  const added = page.locator('[data-fiber-plan-row^="manual-fiber:"]');
  await expect(added.locator(".fiber-actions-cell button")).toHaveText(["×"]);
  await added.getByRole("button", { name: /Remove/ }).click();
  await expect(added).toHaveCount(0);
  await expect(actions.locator("button")).toHaveText(["+"]);
});

test("the plus adds one editable route on the same pole and undo removes it", async ({ page }) => {
  const state = { ...fixture, jobName: "A", excelReviewSource: {
    collection: { headers: ["Id"], rows: [{ Id: "P1" }, { Id: "P2" }] }
  }, makeReadyReferences: [], fiberAssignments: [
    { id: "route", manual: true, poleId: "P1", spanId: "S1", fiberType: "144CT Fiber", installType: "NEW" }
  ] };
  await open(page, "A", JSON.stringify({ state }));
  await expect(page.locator("#jobNameInput")).toHaveValue("A");
  await page.click('[data-view-tab="fiber"]');
  const actions = page.locator('[data-fiber-plan-row="route"]');
  await expect(actions.locator(".fiber-actions-cell button")).toHaveText(["×"]);
  await page.getByRole("button", { name: "Add fiber on P1" }).click();
  const added = page.locator('[data-fiber-plan-row^="manual-fiber:"]');
  await expect(added.locator('[data-fiber-field="fiberType"]')).toBeFocused();
  await expect(added.locator('[data-fiber-field="spanId"]')).toHaveValue("");
  await expect(page.locator(".fiber-remove-btn")).toHaveCount(2);
  const add = page.getByRole("button", { name: "Add fiber on P1", exact: true });
  await expect(add).toHaveCount(1);
  await expect(page.getByRole("button", { name: "Add fiber on P2", exact: true })).toHaveCount(1);
  const firstRow = page.locator(".fiber-plan-table tbody tr").filter({ has: add });
  await expect(firstRow.locator(".fiber-add-cell")).toHaveAttribute("rowspan", "2");
  await expect(page.locator(".fiber-plan-table")).not.toContainText("MR ATTACHMENT");
  const pole = firstRow.locator(".fiber-pole-cell");
  await expect(pole).toHaveCSS("white-space", "nowrap");
  await expect(pole).toHaveAttribute("rowspan", "2");
  expect(await pole.evaluate(cell => cell.scrollWidth <= cell.clientWidth)).toBe(true);
  const plus = await add.boundingBox();
  const crosses = await page.locator(".fiber-remove-btn").evaluateAll(nodes =>
    nodes.map(node => node.getBoundingClientRect().toJSON()));
  expect(plus.x - crosses[0].right).toBeGreaterThanOrEqual(24);
  expect(plus.y).toBeGreaterThan(crosses[0].y);
  expect(plus.y).toBeLessThan(crosses[1].y);
  await page.getByRole("button", { name: "Add fiber on P1" }).click();
  await expect(added).toHaveCount(1);
  await page.keyboard.press("Control+z");
  await expect(added).toHaveCount(0);
  await expect(actions).toBeVisible();
});

test("review uses the latest edits and shows warnings even for a pole with errors", async ({ page }) => {
  const state = { ...fixture, jobName: "test", excelReviewSource: {
    collection: { headers: ["Id", "Sequence"], rows: [{ Id: "P1", Sequence: "P1" }] },
    makeReady: { headers: ["Id", "Attachment Height.display"], rows: [{ Id: "P1", "Attachment Height.display": "22'" }] }
  } };
  await open(page, "test", JSON.stringify({ state }));
  const hoa = page.locator('[data-field="proposedHOA"]:visible').first();
  await hoa.fill("20 ft 6 in");
  await hoa.press("Enter");
  await page.click('[data-view-tab="excelReview"]');
  const mismatch = await page.evaluate(() => ExcelReview.reviewPole("P1").checks.find(c => c.code === "PROPOSED_HOA_MISMATCH"));
  expect(mismatch.expected).toBe("20'6\"");
  const counts = await page.evaluate(() => {
    const warnings = ExcelReview.getResults().flatMap(row => row.checks)
      .filter(check => check.status === "WARNING" && check.applicable !== false && !check.ignored);
    return { all: warnings.length, final: warnings.filter(check => check.phase === "FINAL").length };
  });
  expect(counts.all).toBeGreaterThan(counts.final);
  const badge = page.locator(".review-summary-item.warning strong");
  await expect(badge).toHaveText(String(counts.all));
  await expect(page.locator(".review-summary-item.error strong")).not.toHaveText("0");
  await page.click("#ignoreHoaWarningsBtn");
  await expect(badge).toHaveText(String(counts.final));
  await page.click("#ignoreHoaWarningsBtn");
  await expect(badge).toHaveText(String(counts.all));
});

test("an impossible height is not saved and keeps the typed text", async ({ page }) => {
  await load(page, "A");
  const hoa = page.locator('[data-field="proposedHOA"][data-pole="P1"]:visible').first();
  const saved = () => page.evaluate(() => Object.values(AppStore.getState().spanSides).find(side => side.poleId === "P1").proposedHOA);
  const before = await saved();
  for (const [typed, message] of [["240", "240' is too high. Check the height."], ["-5'", "Height cannot be negative."]]) {
    await hoa.fill(typed);
    await hoa.press("Enter");
    await expect(page.getByText(message).first()).toBeVisible();
    await expect(hoa).toHaveClass(/invalid/);
    await expect(hoa).toHaveValue(typed);
    expect(await saved()).toBe(before);
  }
  await hoa.fill("24");
  await hoa.press("Enter");
  await expect(hoa).not.toHaveClass(/invalid/);
  expect(await saved()).toBe("24'");
});

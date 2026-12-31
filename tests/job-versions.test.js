"use strict";

const assert = require("node:assert/strict");
const { createCalculator } = require("./helpers/calculator-context.js");
const { createIndexedDB } = require("./helpers/browser-storage.js");

const MINUTE = 60 * 1000;

function open() {
  const indexedDB = createIndexedDB();
  const window = createCalculator({ indexedDB });
  const count = () => indexedDB.values("poleCalculatorJobVersions", "content").size;
  const add = (jobName, stateText, now, kind = "auto") => window.JobVersions.add({ jobName, stateText, now, kind, poles: 1 });
  return { indexedDB, versions: window.JobVersions, add, count };
}

async function main() {
  {
    const { versions, add, count } = open();
    await add("Job", "opened", 0, "opened");
    for (let i = 1; i <= 15; i++) await add("Job", `text ${i}`, i * 4 * MINUTE);
    const list = await versions.list("Job");
    assert.equal(list.length, versions.MAX_VERSIONS);
    assert.equal(await versions.read(list[0].id), "text 15");
    assert.equal(await versions.read(list.at(-1).id), "opened", "the job as it was opened stays available");
    assert.equal(count(), versions.MAX_VERSIONS, "removed versions leave no content behind");
    await add("Other", "other", 1);
    assert.equal((await versions.list("JOB")).length, versions.MAX_VERSIONS, "each job has its own versions");
    assert.equal((await versions.list("Other")).length, 1);
    assert.equal((await versions.list()).length, versions.MAX_VERSIONS + 1);
  }

  {
    // Autosave writes every few seconds; the versions must cover real time.
    const { versions, add } = open();
    await add("Job", "a", 0, "manual");
    for (let i = 1; i <= 100; i++) await add("Job", `text ${i}`, i * 5000);
    const list = await versions.list("Job");
    assert.equal(list.length, 4);
    assert.equal(await versions.read(list[0].id), "text 100");
    assert.equal(await versions.read(list.at(-1).id), "a", "a manual save is not merged");
    await add("Job", "text 100", 1000 * MINUTE);
    assert.equal((await versions.list("Job")).length, 4, "an equal version is not repeated");
  }

  {
    const { indexedDB, versions, add } = open();
    await add("Old", "old", 0);
    await add("Job", "one", 1);
    await add("Job", "two", 10 * MINUTE);
    indexedDB.failPut(store => store === "content", 2);
    await add("Job", "three", 20 * MINUTE);
    assert.equal((await versions.list("Old")).length, 0, "the oldest other job makes room first");
    const texts = [];
    for (const item of await versions.list("Job")) texts.push(await versions.read(item.id));
    assert.deepEqual(texts, ["three", "two"], "then the oldest version of this job");
    indexedDB.failPut(store => store === "content", 1000);
    await assert.rejects(add("Job", "four", 30 * MINUTE), { name: "QuotaExceededError" });
    assert.equal((await versions.list("Job")).length, 1, "the last version is never given up");
  }

  console.log("Job versions tests passed");
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});

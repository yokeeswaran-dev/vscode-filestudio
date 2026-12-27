// Time limits of the tests. Another program (or another test file: they run at the same time) can disturb one measurement;
// a real slowdown shows in every one. So a measurement over the limit is taken again, up to 3 times; the limit stays.
'use strict';
const assert = require('node:assert/strict');

/** Set only when a run slows its browser pages on purpose (page.emulateCPUThrottling): the factor. */
const SLOWED = Number(process.env.FS_SLOW) || 1;

/** `measure()` gives a time in ms (or a promise of it). */
async function inTime(measure, limit, what) {
  const got = [];
  while (got.length < 3) {
    got.push(Math.round((await measure()) * 10) / 10);
    if (got.at(-1) < limit) return;
  }
  assert.fail(`${what}: ${got.join(', ')} ms, the limit is ${limit} ms`);
}

/** The time of `run()` in ms, waiting included. */
async function timeOf(run) {
  const start = performance.now();
  await run();
  return performance.now() - start;
}

/** Starts a clock for work without waiting; the function it gives reads it: ms of this process, not of the programs that share the processor. */
function workClock() {
  const start = performance.now();
  const cpu = process.cpuUsage();
  return () => {
    const { user, system } = process.cpuUsage(cpu);
    return Math.min(performance.now() - start, (user + system) / 1000);
  };
}

/** The time of a `run()` that only computes. */
function workOf(run) {
  const time = workClock();
  run();
  return time();
}

module.exports = { SLOWED, inTime, timeOf, workClock, workOf };

// Long mixed sessions ("days") of one format: FS_IT_DAYS=<format>:<seed>[-<last seed>]:<steps>, for example pdf:1-10:60. Not a part of
// the normal run. days/<format>.js exports (seed, steps) => Promise; the same seed gives the same actions.
'use strict';
const [, format, from, to, steps] = /^([a-z-]+):(\d+)(?:-(\d+))?:(\d+)$/.exec(process.env.FS_IT_DAYS ?? '') ?? [];
if (format) {
  const day = require(`./days/${format}`);
  suite(`days ${format}`, () => {
    for (let seed = Number(from); seed <= Number(to ?? from); seed++) test(`seed ${seed}, ${steps} steps`, { timeout: 30 * 60_000 }, () => day(seed, Number(steps)));
  });
}

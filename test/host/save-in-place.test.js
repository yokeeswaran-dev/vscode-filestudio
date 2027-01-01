// The write in place, which every format uses when a temp file + rename would lose the file's Windows permissions or flags
// (or when the Windows tools do not tell them in time): no half-written file without a good copy beside it.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const childProcess = require('node:child_process');

const { vscode, T, host, extensionUri, token, writeTmp } = require('./load-host');

host.createTestApi();
const win = { skip: process.platform !== 'win32' };
const realExec = childProcess.execFile;
beforeEach(() => T.reset());
afterEach(() => {
  host.sheetSaveHooks.fs = fsp;
  childProcess.execFile = realExec;
});

let n = 0;
const OLD = 'the old content, '.repeat(40);
const NEW = 'NEW '.repeat(300);
const file = (name) => writeTmp(`in-place-${++n}-${name}`, OLD);
const text = (uri) => fs.readFileSync(uri.fsPath, 'utf8');
const copies = (uri) => fs.readdirSync(path.dirname(uri.fsPath)).filter((f) => f.includes(path.basename(uri.fsPath)) && f !== path.basename(uri.fsPath));
const attrib = (...args) => childProcess.execFileSync('attrib', args, { encoding: 'utf8' });
const hidden = (uri) => /H/.test(attrib(uri.fsPath).split(uri.fsPath)[0]);

const killed = () => Object.assign(new Error('time limit'), { killed: true, signal: 'SIGTERM', code: null });
/** `answer(cmd, file)`: an error for this run of a tool, or nothing = the real tool. */
function tools(answer) {
  childProcess.execFile = (cmd, args, options, done) => {
    const err = answer(cmd, args[0]);
    return err ? setTimeout(() => done(err, '', ''), 5) : realExec(cmd, args, options, done);
  };
}
/** A file system whose write to `uri` runs `write(handle, buf, off, len, pos)`. */
function faulty(uri, write, more = {}) {
  let armed = true;
  return {
    ...fsp,
    open: async (p, flags, mode) => {
      const handle = await fsp.open(p, flags, mode);
      if (!armed || flags !== 'r+' || p.toLowerCase() !== fs.realpathSync.native(uri.fsPath).toLowerCase()) return handle;
      armed = false;
      return new Proxy(handle, {
        get(target, key) {
          if (key === 'write') return (...args) => write(target, ...args);
          const value = target[key];
          return typeof value === 'function' ? value.bind(target) : value;
        },
      });
    },
    ...more,
  };
}
const half = async (handle, buf, off, len, pos) => {
  await handle.write(buf, off, Math.floor(len / 2), pos);
  throw Object.assign(new Error('no space left'), { code: 'ENOSPC' });
};

for (const flag of ['', '+h', '+s']) {
  test(`the tools run into the time limit and the disk gets full in the middle: the old file is back (${flag || 'no flag'})`, win, async () => {
    const uri = file('full.docx');
    if (flag) attrib(flag, uri.fsPath);
    tools(killed);
    await assert.rejects(host.writeFileSafely(uri, Buffer.from(NEW), { fs: faulty(uri, half) }), /no space left/);
    const back = text(uri);
    const left = copies(uri);
    childProcess.execFile = realExec;
    if (flag) attrib(flag.replace('+', '-'), uri.fsPath);
    assert.equal(back, OLD);
    assert.deepEqual(left, []);
  });
}

test('another program takes the file while the tools are asked: a clear message, the file as it was, no copy left', win, async () => {
  const uri = file('locked.docx');
  tools(killed);
  const fsLocked = {
    ...fsp,
    open: async (p, flags, mode) => {
      if (flags === 'r+' && path.basename(p) === path.basename(uri.fsPath)) throw Object.assign(new Error('EBUSY: resource busy or locked'), { code: 'EBUSY' });
      return fsp.open(p, flags, mode);
    },
    copyFile: async (from, to, mode) => {
      if (path.basename(to) === path.basename(uri.fsPath)) throw Object.assign(new Error('EBUSY: resource busy or locked'), { code: 'EBUSY' });
      return fsp.copyFile(from, to, mode);
    },
  };
  await assert.rejects(host.writeFileSafely(uri, Buffer.from(NEW), { fs: fsLocked, program: 'Word' }), (err) => {
    assert.equal(err.message, `“${path.basename(uri.fsPath)}” is open in another program (for example Word). Close it there, then save again.`);
    return true;
  });
  assert.equal(text(uri), OLD);
  assert.deepEqual(copies(uri), []);
});

test('the copy of the old file is on the disk (not only in the cache) before the file is touched', async () => {
  const uri = file('order.docx');
  fs.linkSync(uri.fsPath, `${uri.fsPath}.link`);
  const steps = [];
  const spy = {
    ...fsp,
    open: async (p, ...rest) => {
      const handle = await fsp.open(p, ...rest);
      const what = p.endsWith('.prev') ? 'copy' : 'file';
      if (what === 'file') steps.push('file opened');
      return new Proxy(handle, {
        get(target, key) {
          if (key === 'sync') return () => (steps.push(`${what} synced`), target.sync());
          const value = target[key];
          return typeof value === 'function' ? value.bind(target) : value;
        },
      });
    },
  };
  const res = await host.writeFileSafely(uri, Buffer.from(NEW), { fs: spy });
  await res.finish();
  assert.deepEqual(steps, ['copy synced', 'file opened', 'file synced']);
  assert.equal(text(uri), NEW);
});

test('the process ends in the middle of the write: the old file is beside it, and opening the damaged file names it (every format)', win, async () => {
  for (const ext of ['xlsx', 'docx', 'pptx', 'pdf']) {
    const uri = file(`crash.${ext}`);
    tools(killed);
    let stopped;
    const reached = new Promise((resolve) => (stopped = resolve));
    void host.writeFileSafely(uri, Buffer.from(NEW), {
      fs: faulty(uri, async (handle, buf, off, len, pos) => {
        await handle.write(buf, off, Math.floor(len / 2), pos);
        await handle.close();
        stopped();
        return new Promise(() => undefined);
      }),
    });
    await reached;
    childProcess.execFile = realExec;
    assert.notEqual(text(uri), OLD);
    const [copy] = copies(uri);
    assert.match(copy, /\.prev$/);
    const prev = path.join(path.dirname(uri.fsPath), copy);
    assert.equal(fs.readFileSync(prev, 'utf8'), OLD);
    const shown = await loadError(ext, uri);
    assert.ok(shown.includes(copy), `${ext}: ${shown}`);
  }
});

async function loadError(ext, uri) {
  const Provider = { xlsx: 'SheetEditorProvider', docx: 'DocxViewerProvider', pptx: 'PptxViewerProvider', pdf: 'PdfViewerProvider' }[ext];
  const provider = new host[Provider](extensionUri);
  const doc = await provider.openCustomDocument(uri, {}, token);
  const loaded = await doc.loading;
  return String(doc.loadError?.message ?? loaded?.error ?? loaded?.message ?? JSON.stringify(loaded));
}

test('one tool fails or hangs and the other answers: the permissions and the flags are kept', win, async () => {
  const fail = () => Object.assign(new Error('failed'), { code: 5, killed: false });
  const cases = {
    'attrib fails': (cmd) => cmd === 'attrib' && fail(),
    'attrib hangs': (cmd) => cmd === 'attrib' && killed(),
    'icacls fails': (cmd) => cmd === 'icacls' && fail(),
    'icacls hangs': (cmd) => cmd === 'icacls' && killed(),
    'icacls fails for the file only': (cmd, f) => cmd === 'icacls' && !f.endsWith('.tmp') && fail(),
    'attrib fails for the file only': (cmd, f) => cmd === 'attrib' && !f.endsWith('.tmp') && fail(),
    'icacls hangs for the new file only': (cmd, f) => cmd === 'icacls' && f.endsWith('.tmp') && killed(),
  };
  for (const [name, answer] of Object.entries(cases)) {
    // What the working tool tells is used: the permissions when attrib fails, the flag when icacls fails.
    for (const what of name.endsWith('fails') ? [name.startsWith('attrib') ? 'acl' : 'flag'] : ['acl', 'flag']) {
      const uri = file('one.docx');
      if (what === 'flag') attrib('+h', uri.fsPath);
      else childProcess.execFileSync('icacls', [uri.fsPath, '/inheritance:r', '/grant:r', `${process.env.USERNAME}:(F)`]);
      tools(answer);
      const res = await host.writeFileSafely(uri, Buffer.from(NEW));
      await res.finish();
      childProcess.execFile = realExec;
      assert.equal(text(uri), NEW);
      if (what === 'flag') {
        assert.ok(hidden(uri), `${name}: the Hidden flag`);
        attrib('-h', uri.fsPath);
      } else {
        assert.doesNotMatch(childProcess.execFileSync('icacls', [uri.fsPath], { encoding: 'utf8' }), /\(I\)/, `${name}: the permissions`);
      }
      assert.deepEqual(copies(uri), []);
    }
  }
});

test('both tools fail for every file (a file system without permissions): still a temp file and a rename', win, async () => {
  const uri = file('fat.docx');
  tools(() => Object.assign(new Error('failed'), { code: 5, killed: false }));
  const res = await host.writeFileSafely(uri, Buffer.from(NEW));
  assert.equal(res.inPlace, false);
  assert.equal(text(uri), NEW);
});

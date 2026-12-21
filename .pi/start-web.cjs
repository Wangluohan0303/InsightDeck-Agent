// Start a loopback-only Pi Web instance with isolated settings and shared Pi models/login.
const fs = require('node:fs');
const path = require('node:path');
const net = require('node:net');
const { spawn, spawnSync } = require('node:child_process');
const { setTimeout: sleep } = require('node:timers/promises');

const project = path.resolve(__dirname, '..');
const port = 30142;
const host = '127.0.0.1';
const origin = `http://${host}:${port}`;

function modelLinks(profile, standardAgent) {
  const samePath = (a, b) => path.resolve(a).toLowerCase() === path.resolve(b).toLowerCase();
  if (samePath(profile, standardAgent)) throw new Error('The Bridge and global agent directories must be different.');
  return ['models.json', 'models-store.json', 'auth.json'].flatMap(name => {
    const source = path.join(standardAgent, name);
    const dest = path.join(profile, name);
    if (!fs.existsSync(source)) return [];
    if (!fs.statSync(source).isFile()) throw new Error(`Global ${name} is not a regular file.`);
    let stat;
    try { stat = fs.lstatSync(dest); } catch (error) { if (error.code !== 'ENOENT') throw error; }
    if (stat?.isSymbolicLink() && samePath(fs.realpathSync(dest), fs.realpathSync(source))) return [];
    // Do not replace Bridge-specific accounts or configured models.
    if (stat && (!stat.isFile() || stat.size > 64 || !/^\{\s*\}$/.test(fs.readFileSync(dest, 'utf8').trim()))) {
      throw new Error(`Bridge already has its own ${name}; it was not replaced.`);
    }
    return [{ source, dest, exists: !!stat }];
  });
}

function linkModels(links) {
  for (const { source, dest, exists } of links) {
    // Empty bootstrap files are replaced atomically only after a link was created.
    const staging = exists ? `${dest}.bridge-link-${process.pid}` : dest;
    try { fs.symlinkSync(source, staging, 'file'); } catch (error) {
      if (['EPERM', 'EACCES', 'ENOSYS'].includes(error.code)) {
        throw new Error('Windows did not allow model/login symlinks. Enable Windows Developer Mode, then run this launcher again as your normal user. No credentials were copied.');
      }
      throw error;
    }
    if (exists) {
      try { fs.renameSync(staging, dest); } catch (error) {
        fs.unlinkSync(staging); // Remove only the link this call just created, never the global file.
        throw error;
      }
    }
  }
}

async function start() {
  const { APPDATA, LOCALAPPDATA, USERPROFILE } = process.env;
  if (!APPDATA || !LOCALAPPDATA || !USERPROFILE) throw new Error('Windows user directories are unavailable.');
  const cli = path.join(APPDATA, 'npm', 'node_modules', '@agegr', 'pi-web', 'bin', 'pi-web.js');
  if (!fs.existsSync(cli)) throw new Error('The global pi-web installation was not found. Nothing was installed.');
  for (const name of ['consulting-ppt', 'pptx']) {
    if (!fs.existsSync(path.join(project, '.pi', 'skills', name, 'SKILL.md'))) throw new Error(`Project skill not found: ${name}`);
  }

  const profile = path.join(LOCALAPPDATA, 'ProjectBridge', 'pi-web-agent');
  const env = { ...process.env, PI_CODING_AGENT_DIR: profile, PI_WEB_APP_NAME: 'Project Bridge', PI_WEB_SKIP_VERSION_CHECK: '1' };
  delete env.PI_CODING_AGENT_SESSION_DIR;
  if (process.argv.includes('--stop')) {
    const stopped = spawnSync(process.execPath, [cli, 'stop', '--port', String(port)], { env, stdio: 'inherit', windowsHide: true });
    if (stopped.error) throw stopped.error;
    process.exitCode = stopped.status ?? 1;
    return;
  }
  const standardAgent = path.resolve((process.env.PI_CODING_AGENT_DIR || path.join(USERPROFILE, '.pi', 'agent')).replace(/^~(?=[\\/])/, USERPROFILE));
  const webExtension = path.resolve(standardAgent, 'npm', 'node_modules', 'pi-web-access', 'dist', 'index.js');
  fs.mkdirSync(profile, { recursive: true });
  const settings = {
    // Filter loose user skills, including ~/.agents/skills; project skills still load.
    skills: ['!**'],
    extensions: ['-builtin:mcp', '-builtin:codemode', '-builtin:tool-search'],
  };
  if (fs.existsSync(webExtension)) settings.extensions.push(webExtension);
  // Load only the extension entry, not the package's bundled Skill.
  const askUserExtension = path.resolve(standardAgent, 'npm', 'node_modules', 'pi-ask-user', 'index.ts');
  if (fs.existsSync(askUserExtension)) settings.extensions.push(askUserExtension);
  try {
    fs.writeFileSync(path.join(profile, 'settings.json'), JSON.stringify(settings, null, 2) + '\n', { flag: 'wx' });
  } catch (error) {
    if (error.code !== 'EEXIST') throw error; // Never overwrite the dedicated profile's saved settings.
  }

  const runDir = path.join(profile, 'pi-web-run');
  const findRun = () => {
    if (!fs.existsSync(runDir)) return undefined;
    return fs.readdirSync(runDir).filter(name => name.endsWith('.json')).map(name => {
      try { return JSON.parse(fs.readFileSync(path.join(runDir, name), 'utf8')); } catch { return null; }
    }).find(record => record && record.port === port && record.url === origin && [record.pid, record.nextPid].some(pid => {
      if (!Number.isInteger(pid) || pid < 1) return false;
      try { process.kill(pid, 0); return true; } catch { return false; }
    }));
  };
  const answering = async () => {
    try {
      const response = await fetch(origin, { redirect: 'manual', signal: AbortSignal.timeout(900) });
      await response.body?.cancel();
      return response.status < 500;
    } catch { return false; }
  };
  const portInUse = () => new Promise((resolve, reject) => {
    const server = net.createServer();
    server.once('error', error => error.code === 'EADDRINUSE' ? resolve(true) : reject(error));
    server.listen(port, host, () => server.close(() => resolve(false)));
  });

  const links = modelLinks(profile, standardAgent);
  const running = findRun() && await answering();
  if (running && links.length) {
    throw new Error(`Bridge is running on port ${port}. After your tasks finish, run start-ppt.cmd --stop, then launch again. No running process was stopped.`);
  }
  if (!running) {
    if (await portInUse()) throw new Error(`Port ${port} is occupied (or Pi Web is still starting). The existing service was not stopped.`);
    linkModels(links);
    let ended;
    const child = spawn(process.execPath, [cli, '--hostname', host, '--port', String(port), '--no-open'], {
      cwd: project, env, detached: true, windowsHide: true, stdio: 'ignore',
    });
    child.on('error', error => { ended = error.message; });
    child.on('exit', (code, signal) => { ended = String(code ?? signal); });
    child.unref();
    const deadline = Date.now() + 25000;
    while (!(findRun() && await answering())) {
      if (ended !== undefined) throw new Error(`Pi Web exited during startup (${ended}).`);
      if (Date.now() >= deadline) throw new Error('Pi Web did not become ready in time. No running process was stopped.');
      await sleep(350);
    }
  }

  const url = `${origin}/?cwd=${encodeURIComponent(project)}`;
  if (process.argv.includes('--no-browser')) {
    console.log(url);
    return;
  }
  const browser = spawn('powershell.exe', [
    '-NoProfile', '-NonInteractive', '-Command', 'Start-Process -FilePath $env:BRIDGE_OPEN_URL',
  ], { env: { ...process.env, BRIDGE_OPEN_URL: url }, windowsHide: true, stdio: 'ignore' });
  await new Promise((resolve, reject) => {
    browser.once('error', reject);
    browser.once('exit', code => code === 0 ? resolve() : reject(new Error(`Could not open the browser. Open ${url} manually.`)));
  });
}

start().catch(error => { console.error(`Project Bridge: ${error.message}`); process.exitCode = 1; });

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const http = require('node:http');
const { spawn } = require('node:child_process');

function run(script, env) {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [script], { env: { ...process.env, ...env }, cwd: path.resolve(__dirname, '..') });
    let output = '';
    child.stdout.on('data', data => output += data);
    child.stderr.on('data', data => output += data);
    child.on('close', code => resolve({ code, output }));
  });
}

test('notes generation fails safely and publishes only the exact successful event output', async () => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'octant-research-'));
  const notes = path.join(dir, 'notes.md');
  const manifest = path.join(dir, 'manifest');
  let mode = 'valid';
  const server = http.createServer((req, res) => {
    req.resume();
    res.setHeader('Content-Type', 'application/json');
    res.end(JSON.stringify(mode === 'valid' ? { output: JSON.stringify({ topLean: { title: 'Alpha One' }, researchAngles: [] }) } : { accepted: true }));
  });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const env = {
    EVENT_RESEARCH_MD_PATH: notes, RESEARCH_OUTPUT_DIR: dir,
    RESEARCH_EVENT_NAME: 'UFC Test', RESEARCH_EVENT_ID: 'ufc-test',
    RESEARCH_EXPECTED_FIGHTS: JSON.stringify(['Alpha One vs Beta Two']),
    RESEARCH_OUTPUT_MANIFEST: manifest,
    N8N_RESEARCH_ANGLES_WEBHOOK_URL: `http://127.0.0.1:${server.address().port}/`,
  };
  try {
    await fs.writeFile(notes, '# Notes\nNo matchup headings');
    assert.notEqual((await run('oracle/generate-research-ai-results.js', env)).code, 0);
    await fs.writeFile(notes, '### Wrong Fighter vs Other Fighter\nNotes');
    assert.notEqual((await run('oracle/generate-research-ai-results.js', env)).code, 0);
    await fs.writeFile(notes, '1. One Alpha (-200) vs Beta Two (+170)\nDetailed research notes.');
    mode = 'empty';
    assert.notEqual((await run('oracle/generate-research-ai-results.js', env)).code, 0);
    await assert.rejects(fs.readFile(manifest));
    mode = 'valid';
    const generated = await run('oracle/generate-research-ai-results.js', env);
    assert.equal(generated.code, 0, generated.output);
    const source = await fs.readFile(manifest, 'utf8');
    const published = await run('oracle/publish-research-api-result.js', { ...env, RESEARCH_PUBLISH_SOURCE: source });
    assert.equal(published.code, 0, published.output);
    const activePath = path.join(dir, 'active-research-angles.json');
    const active = JSON.parse(await fs.readFile(activePath, 'utf8'));
    assert.equal(active.eventId, 'ufc-test');
    assert.ok(active.publishedAt);
    const invalid = path.join(dir, 'bad-research-angles.json');
    await fs.writeFile(invalid, JSON.stringify({ fights: [{ status: 'error', aiResult: null }] }));
    assert.notEqual((await run('oracle/publish-research-api-result.js', { ...env, RESEARCH_PUBLISH_SOURCE: invalid })).code, 0);
    assert.deepEqual(JSON.parse(await fs.readFile(activePath, 'utf8')), active);
  } finally {
    await new Promise(resolve => server.close(resolve));
    await fs.rm(dir, { recursive: true, force: true });
  }
});

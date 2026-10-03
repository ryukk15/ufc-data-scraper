"""Apply the prepared bundle on Belfry after backing up every replaced file."""
from datetime import datetime, timezone
from pathlib import Path
import shutil
import subprocess
import tarfile

root = Path('/home/ryuk/belfry')
backup = root / 'deployment-backups' / datetime.now(timezone.utc).strftime('%Y%m%d-%H%M%S')
backup.mkdir(parents=True, mode=0o700)
scraper = root / 'ufc-stat-scraper'
# Stop only our worker before swapping its code; cron jobs use a shared lock.
subprocess.run(['pm2', 'stop', 'octant-runner'], check=True)
import sys
sys.path.insert(0, str(scraper))
from runner_state import acquire_lock
lock = acquire_lock()
if not lock:
    subprocess.run(['pm2', 'restart', 'octant-runner'], check=True)
    raise SystemExit('An update is running. Wait for it to finish, then retry.')
try:
    with tarfile.open(root / 'octant-automatic-updates.tgz') as bundle:
        for item in bundle.getmembers():
            path = root / item.name
            if not str(path.resolve()).startswith(str(root) + '/'):
                raise ValueError('Unexpected bundle path')
            if path.is_file():
                destination = backup / item.name
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(path, destination)
        bundle.extractall(root, filter='data')
    env = scraper / '.env'
    shutil.copy2(env, backup / 'scraper.env')
    (backup / 'scraper.env').chmod(0o600)
    lines = env.read_text().splitlines()
    if not any(line.startswith('FIGHT_INTEL_WEBHOOK_URL=') for line in lines):
        lines.append('FIGHT_INTEL_WEBHOOK_URL=http://127.0.0.1:5678/webhook/fight-intel-extractor')
        env.write_text('\n'.join(lines) + '\n')
        env.chmod(0o600)
    subprocess.run(['node', '--check', str(root / 'octant-api/index.js')], check=True)
    subprocess.run(['python3', '-m', 'unittest', 'discover', '-s', 'tests', '-v'], cwd=scraper, check=True)
    subprocess.run(['node', '--test', 'tests/research-flow.test.cjs'], cwd=scraper, check=True)
    # Make the next timer tick immediately refresh card dates and results.
    state = scraper / 'output/automatic-update-state.json'
    if state.exists():
        import json
        values = json.loads(state.read_text())
        values.pop('cards', None)
        values.pop('cards_attempt', None)
        state.write_text(json.dumps(values, indent=2) + '\n')
finally:
    lock.close()
    subprocess.run(['pm2', 'restart', 'octant-runner'], check=True)
subprocess.run(['pm2', 'restart', 'octant-api'], check=True)
subprocess.run(['pm2', 'save'], check=True)
print('Final backend patch installed. Backup:', backup)

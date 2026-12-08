"""Create a source release from an explicit allowlist. Never package credentials."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import json
import argparse

root = Path(__file__).resolve().parent.parent
version = json.loads((root / 'package.json').read_text(encoding='utf-8'))['version']
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--output-name', default=f'priority-assistant-addin-v{version}.zip', help='ZIP filename in the parent directory; no directory components')
args = parser.parse_args()
if Path(args.output_name).name != args.output_name or not args.output_name.lower().endswith('.zip'):
    parser.error('--output-name must be a ZIP filename without a directory')
target = root.parent / args.output_name
files = [root / name for name in ['README.md', 'README.zh-CN.md', 'LICENSE', 'package.json', 'server.mjs', 'mail-session.mjs', 'codex-bridge.mjs', 'manifest.xml', 'start.cmd', 'setup-outlook.cmd', '.env.example', '.gitignore']]
for directory in ['public', 'scripts', 'tests', 'docs', f'verification/v{version}']:
    if (root / directory).exists():
        files.extend(path for path in (root / directory).rglob('*') if path.is_file())
allowed_suffixes = {'.md', '.json', '.mjs', '.js', '.html', '.css', '.xml', '.cmd', '.ps1', '.py', '.png', '.jpg', '.txt', '.example'}
files = sorted(set(path for path in files if path.exists() and (path.suffix in allowed_suffixes or path.name in {'.gitignore', 'LICENSE'})))
for path in files:
    relative = path.relative_to(root)
    assert path.resolve().is_relative_to(root), 'Source path escaped the project'
    assert 'certs' not in relative.parts and '.local' not in relative.parts and path.name != '.env', 'Private configuration must never be distributed'
with ZipFile(target, 'w', ZIP_DEFLATED) as archive:
    for path in files:
        archive.write(path, Path(root.name) / path.relative_to(root))
with ZipFile(target) as archive:
    assert archive.testzip() is None
    assert not any('/certs/' in name or name.endswith('/.env') or name.endswith(('.pem', '.key', '.cer')) for name in archive.namelist())
print(f'{target}\n{len(files)} files, {target.stat().st_size} bytes; credentials and certificates excluded.')

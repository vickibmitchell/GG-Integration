"""
glueup_env.py — Load GlueUp credentials from the environment or a local .env file.

Credentials are never stored in this repository. Each script calls
require('GLUEUP_SK') (or similar) to get a value.

Where values come from, in order:
  1. Environment variables already set (Cloud Run sets these, or Secret
     Manager supplies them — see GlobalGlueUpSync.py / ICFGlueUpSync.py).
  2. A .env file, looked for in: the current folder, the scripts/ folder,
     and the repository root. Copy config/.env.example to .env and fill it in.

No extra packages are needed (python-dotenv is not required).
"""

import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_ENV_LOCATIONS = [
    os.path.join(os.getcwd(), '.env'),
    os.path.join(_HERE, '.env'),
    os.path.join(os.path.dirname(_HERE), '.env'),
]


def _load_dotenv() -> None:
    """Read KEY=VALUE lines from the first .env found. Existing env vars win."""
    seen = set()
    for path in _ENV_LOCATIONS:
        path = os.path.abspath(path)
        if path in seen or not os.path.isfile(path):
            continue
        seen.add(path)
        with open(path, encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#') or '=' not in line:
                    continue
                key, value = line.split('=', 1)
                key = key.strip()
                if key.startswith('export '):
                    key = key[len('export '):].strip()
                value = value.strip()
                if len(value) >= 2 and value[0] == value[-1] and value[0] in ('"', "'"):
                    value = value[1:-1]
                os.environ.setdefault(key, value)


_load_dotenv()


def get(name: str, default: str = '') -> str:
    """Return an environment value, or the default if it is not set."""
    return os.environ.get(name, default)


def require(name: str) -> str:
    """Return an environment value, or stop with a clear message if missing."""
    value = os.environ.get(name, '').strip()
    if not value or value.startswith('your_'):
        print(f'✗ {name} is not set.')
        print('  Copy config/.env.example to .env (in the repository root),')
        print(f'  fill in {name}, and run the script again.')
        print('  The value is in the password manager.')
        sys.exit(1)
    return value

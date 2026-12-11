import os
from functools import lru_cache

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_DIR = os.path.dirname(SCRIPT_DIR)
SETTINGS_DIR = os.path.join(REPO_DIR, 'Settings')
VARIABLE_SETTINGS_FILE = os.path.join(SETTINGS_DIR, 'preference-settings.txt')
LLM_SETTINGS_FILE = os.path.join(SETTINGS_DIR, 'llm-settings.txt')
SEC_FORMS_FILE = os.path.join(SETTINGS_DIR, 'sec-fetch-cache-settings.txt')
REPO_ENV_FILE = os.path.join(REPO_DIR, '.env')
WORKSPACE_ENV_FILE = os.path.join(
    os.path.expanduser("~"), ".openclaw", "workspace", ".env"
)


def _parse_key_value_file(path):
    settings = {}
    with open(path, 'r', encoding='utf-8') as f:
        for raw_line in f:
            line = raw_line.strip()
            if not line or line.startswith('#') or '=' not in line:
                continue
            key, value = line.split('=', 1)
            settings[key.strip()] = value.strip()
    return settings


@lru_cache(maxsize=1)
def load_settings(path=VARIABLE_SETTINGS_FILE):
    return _parse_key_value_file(path)


@lru_cache(maxsize=1)
def load_workspace_env():
    if os.path.exists(WORKSPACE_ENV_FILE):
        return _parse_key_value_file(WORKSPACE_ENV_FILE)
    return {}


@lru_cache(maxsize=1)
def load_repo_env(path=None):
    """Load secrets and account settings from this agent's private .env."""
    env_path = path or REPO_ENV_FILE
    if os.path.exists(env_path):
        return _parse_key_value_file(env_path)
    return {}


@lru_cache(maxsize=1)
def load_llm_settings(path=LLM_SETTINGS_FILE):
    return _parse_key_value_file(path)


@lru_cache(maxsize=1)
def load_sec_forms_settings(path=SEC_FORMS_FILE):
    return _parse_key_value_file(path)


def get_setting(key, default=None):
    # Prefer this agent's private .env, then workspace .env, then local settings.
    value = load_repo_env().get(key)
    if value is not None:
        return value
    value = load_workspace_env().get(key)
    if value is not None:
        return value
    return load_settings().get(key, default)


def get_env_setting(key, default=None):
    """Read an account/secret setting without falling back to plaintext settings."""
    process_value = os.environ.get(key)
    if process_value is not None:
        return process_value
    value = load_repo_env().get(key)
    if value is not None:
        return value
    return load_workspace_env().get(key, default)


def get_llm_setting(key, default=None):
    return load_llm_settings().get(key, default)


def get_sec_forms_setting(key, default=None):
    return load_sec_forms_settings().get(key, default)


def get_sec_forms_list(key, default=None):
    value = get_sec_forms_setting(key)
    if value is None or value == '':
        return list(default) if default is not None else []
    return [item.strip() for item in value.split(',') if item.strip()]


def get_sec_forms_map(prefix='FUND_FORM:', default=None):
    forms_map = {}
    for key, value in load_sec_forms_settings().items():
        if key.startswith(prefix):
            forms_map[key[len(prefix):]] = value
    if forms_map:
        return forms_map
    return dict(default) if default is not None else {}


def get_sec_forms_int_setting(key, default=0):
    value = get_sec_forms_setting(key)
    if value is None or value == '':
        return default
    return int(value)


def get_sec_forms_float_setting(key, default=0.0):
    value = get_sec_forms_setting(key)
    if value is None or value == '':
        return default
    return float(value)


def get_bool_setting(key, default=False):
    value = get_setting(key)
    if value is None or value == '':
        return default
    return value.strip().lower() in {'1', 'true', 'yes', 'on'}


def get_int_setting(key, default=0):
    value = get_setting(key)
    if value is None or value == '':
        return default
    return int(value)


def get_float_setting(key, default=0.0):
    value = get_setting(key)
    if value is None or value == '':
        return default
    return float(value)


def get_llm_int_setting(key, default=0):
    value = get_llm_setting(key)
    if value is None or value == '':
        return default
    return int(value)


def get_llm_float_setting(key, default=0.0):
    value = get_llm_setting(key)
    if value is None or value == '':
        return default
    return float(value)


def resolve_repo_path(value, default=None):
    resolved_value = value if value not in (None, '') else default
    if resolved_value in (None, ''):
        return resolved_value
    if os.path.isabs(resolved_value):
        return resolved_value
    return os.path.join(REPO_DIR, resolved_value)

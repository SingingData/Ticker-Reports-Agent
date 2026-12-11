import os
import tempfile
import unittest
from unittest.mock import patch

import settings_loader


class SettingsLoaderTests(unittest.TestCase):
    def setUp(self):
        settings_loader.load_repo_env.cache_clear()
        settings_loader.load_workspace_env.cache_clear()
        settings_loader.load_settings.cache_clear()

    def tearDown(self):
        settings_loader.load_repo_env.cache_clear()
        settings_loader.load_workspace_env.cache_clear()
        settings_loader.load_settings.cache_clear()

    def test_repo_env_overrides_workspace_and_local_settings(self):
        with tempfile.TemporaryDirectory() as directory:
            env_path = os.path.join(directory, '.env')
            with open(env_path, 'w', encoding='utf-8') as handle:
                handle.write('GMAIL_ADDRESS=repo@example.com\n')
                handle.write('User_Agent=Ticker/1.0 (sec@example.com)\n')
            with patch.object(settings_loader, 'REPO_ENV_FILE', env_path), \
                    patch.object(settings_loader, 'WORKSPACE_ENV_FILE', '/missing/workspace.env'), \
                    patch.object(settings_loader, 'VARIABLE_SETTINGS_FILE', '/missing/settings.txt'), \
                    patch.dict(os.environ, {
                        'GMAIL_ADDRESS': 'repo@example.com',
                        'User_Agent': 'Ticker/1.0 (sec@example.com)',
                    }):
                self.assertEqual(
                    settings_loader.get_env_setting('GMAIL_ADDRESS'),
                    'repo@example.com',
                )
                self.assertEqual(
                    settings_loader.get_env_setting('User_Agent'),
                    'Ticker/1.0 (sec@example.com)',
                )

    def test_secret_lookup_does_not_fall_back_to_plaintext_settings(self):
        with tempfile.TemporaryDirectory() as directory:
            settings_path = os.path.join(directory, 'preference-settings.txt')
            with open(settings_path, 'w', encoding='utf-8') as handle:
                handle.write('GMAIL_APP_PASSWORD=legacy-secret\n')
            with patch.object(settings_loader, 'REPO_ENV_FILE', '/missing/repo.env'), \
                    patch.object(settings_loader, 'WORKSPACE_ENV_FILE', '/missing/workspace.env'), \
                    patch.object(settings_loader, 'VARIABLE_SETTINGS_FILE', settings_path), \
                    patch.dict(os.environ, {}):
                os.environ.pop('GMAIL_APP_PASSWORD', None)
                self.assertIsNone(settings_loader.get_env_setting('GMAIL_APP_PASSWORD'))

    def test_process_environment_overrides_repo_env(self):
        with tempfile.TemporaryDirectory() as directory:
            env_path = os.path.join(directory, '.env')
            with open(env_path, 'w', encoding='utf-8') as handle:
                handle.write('DISABLE_EMAIL=0\n')
            with patch.object(settings_loader, 'REPO_ENV_FILE', env_path), \
                    patch.dict(os.environ, {'DISABLE_EMAIL': '1'}):
                self.assertEqual(settings_loader.get_env_setting('DISABLE_EMAIL'), '1')


if __name__ == '__main__':
    unittest.main()

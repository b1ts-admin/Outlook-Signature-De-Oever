import { defineConfig } from 'vitest/config';
import settings from './tests/fixture-settings.json' with { type: 'json' };

export default defineConfig({
  define: {
    __SETTINGS__: JSON.stringify({
      ...settings,
      configured: true,
    }),
  },
  test: { environment: 'node', restoreMocks: true, clearMocks: true },
});

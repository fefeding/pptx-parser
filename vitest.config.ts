import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    globals: true,
    environment: 'jsdom',
    coverage: {
      provider: 'v8',
      reporter: ['text', 'json', 'html'],
      // Only the published library is measured; the VSIX host/webview has its own verify script.
      include: ['src/**/*.ts'],
      exclude: [
        'node_modules/',
        'dist/',
        'test/',
        'vscode/',
        'examples/',
        '**/*.test.ts',
        '**/*.spec.ts',
        '**/*.config.*',
      ],
      thresholds: {
        lines: 40,
        functions: 40,
        branches: 45,
        statements: 40,
      },
    },
    setupFiles: [],
  },
});

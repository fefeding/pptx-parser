import { defineConfig, configDefaults } from 'vitest/config';

export default defineConfig({
  test: {
    globals: true,
    environment: 'jsdom',
    // 插件有自己的 vitest.config.ts + `npm run verify`，其 host 侧模块依赖 tsconfig paths
    // 才能解析 @fefeding/ppt-parser；根测试不应收集 vscode/test（与 coverage.exclude 口径一致）。
    exclude: [...configDefaults.exclude, 'vscode/**'],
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

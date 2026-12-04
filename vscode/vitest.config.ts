import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  // 宿主测试只覆盖纯逻辑（放映解析、包检查格式化），不需要 DOM；
  // 用 node 环境也免去了独立安装时额外的 jsdom 依赖。
  resolve: {
    alias: [
      // 与 tsconfig.json 的 paths 保持一致，测试 host 侧模块时能解析到本地 parser 源码。
      // 用精确匹配，避免把 /chart-renderer 等子路径也拼到 index.ts 后面。
      { find: /^@fefeding\/ppt-parser$/, replacement: fileURLToPath(new URL('../src/index.ts', import.meta.url)) }
    ]
  },
  test: {
    environment: 'node',
    include: ['test/**/*.test.ts'],
  },
});

import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    include: ['../../tests/InkCraft.Wps.Tests/**/*.test.ts'],
    environment: 'node'
  }
});

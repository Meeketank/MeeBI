// `npm run bench`: measures how big a workbook MeeBI handles and how long each step takes.
// Kept out of `npm test` because it takes minutes and its numbers depend on the machine.
import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: { environment: 'node', setupFiles: ['./vitest.setup.ts'], include: ['bench/**/*.bench.ts'], testTimeout: 1_800_000, hookTimeout: 600_000, pool: 'forks', poolOptions: { forks: { singleFork: true, execArgv: ['--expose-gc', '--max-old-space-size=4096'] } } },
});

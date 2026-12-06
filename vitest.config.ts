import {
  defineConfig,
  type TestProjectInlineConfiguration,
} from "vitest/config";

// The suite passed two shuffled-order runs without per-file isolation; set this to true to switch isolation back on.
const isolatesTestFiles = false;

// Exported so a workspace root can run them in its own vitest run; vitest never expands a nested project's projects.
export const frameworkProjects: TestProjectInlineConfiguration[] = [
  {
    extends: true,
    root: import.meta.dirname,
    test: {
      name: "framework",
      include: ["{src,dev}/**/*.test.ts"],
      setupFiles: ["dev/installDevConfigs.ts"],
      isolate: isolatesTestFiles,
    },
  },
  {
    extends: true,
    root: import.meta.dirname,
    test: {
      name: "valueKinds",
      include: ["valueKinds/**/*.test.ts"],
      setupFiles: ["valueKinds/installValueKindsConfigs.ts"],
      isolate: isolatesTestFiles,
    },
  },
  {
    extends: true,
    root: import.meta.dirname,
    test: {
      name: "scripts",
      include: ["scripts/**/*.test.ts", "vitest.config.test.ts"],
      setupFiles: ["dev/installDevConfigs.ts"],
      isolate: isolatesTestFiles,
    },
  },
];

// A workspace root running these tests in a Check slot sets the slot's test workers; with none, at most 2, never the
// machine's core count.
function testWorkersOf(env: NodeJS.ProcessEnv): number {
  const count = Number(env.CHECK_SLOT_TEST_WORKERS);
  return Number.isInteger(count) && count > 0 ? count : 2;
}

export default defineConfig({
  // Tests run in Vite's server environment, so the source condition goes on ssr.
  ssr: { resolve: { conditions: ["source"] } },
  test: {
    environment: "node",
    maxWorkers: testWorkersOf(process.env),
    restoreMocks: true,
    unstubGlobals: true,
    projects: frameworkProjects,
    coverage: {
      provider: "v8",
      reporter: ["text", "html"],
      include: ["src/**/*.ts"],
      exclude: [
        "src/**/*.test.ts",
        "src/testSupport/**",
        "src/TypeDeclarations/**",
      ],
    },
  },
});

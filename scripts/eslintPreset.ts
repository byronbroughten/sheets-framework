import { existsSync, readFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";

import { styleSyntax, variableNaming } from "@byronbroughten/code-style/eslint";
import type { ESLint, Linter, Rule } from "eslint";

interface SyntaxCheck {
  selector: string;
  message: string;
}

// The framework's own checks, for the framework and its apps alike; each has a rule id of its own rather than a place in no-restricted-syntax's shared list, so its suppressions grow only when it lands.
const frameworkPlugin: ESLint.Plugin = {
  rules: {
    "no-make-structured-config": syntaxRuleOf({
      selector: "CallExpression[callee.name='makeStructuredConfig']",
      message:
        "A registry keyed by a finite name union takes a plain `: Type` annotation, not makeStructuredConfig, which stays for the generated config files (the framework's docs/code-style.md, Types).",
    }),
    "endpoint-test-through-run": syntaxRuleOf({
      selector:
        "CallExpression > MemberExpression.callee:matches([property.name='action'], [property.value='action'])",
      message:
        "Test an endpoint through EndpointRun, never by calling its action (the framework's docs/code-style.md, Tests).",
    }),
    "no-collaborator-test": noCollaboratorTest(),
  },
};

const requestRecordingMessage =
  "Assert the grid a write leaves through stubSheetsService()'s grid, not requests a hand-rolled batchUpdate records; only GoogleSheetsAPI.test.ts tests the request mapping (docs/code-style/tests.md, Grid state over requests).";
const requestRecordingSyntax = [
  "ObjectExpression > Property[key.name='batchUpdate']",
  "ObjectExpression > Property[key.value='batchUpdate']",
].map((selector) => ({ selector, message: requestRecordingMessage }));

const frameworkPackage = "@byronbroughten/sheets-framework";
const platformMessage =
  "Google Sheets code lives only in the framework's src/00_Source/GoogleSheets/. Everything else takes a platform-neutral type or a return value that the entry point handles.";
interface ImportPattern {
  regex: string;
  message: string;
}

export const platformImportPattern: ImportPattern = {
  regex: "GoogleSheets/",
  message: platformMessage,
};

// One copy for the framework and its apps, so the platform boundary can't drift between them.
export function sheetsSrcBlocks(platformIgnores: string[]): Linter.Config[] {
  return [
    { plugins: { framework: frameworkPlugin } },
    // Tests keep bare T, K and V, like the domain-free utilities each package names itself.
    {
      files: ["**/*.test.ts"],
      rules: {
        "@typescript-eslint/naming-convention": ["error", variableNaming],
      },
    },
    // The collaborator rule has no fix, so existing violations wait in the suppressions file.
    {
      files: ["**/*.test.ts"],
      rules: {
        "framework/endpoint-test-through-run": "error",
        "framework/no-collaborator-test": "error",
      },
    },
    {
      files: ["**/*.{ts,mts,js,mjs}"],
      ignores: ["**/generated/**"],
      rules: { "framework/no-make-structured-config": "error" },
    },
    {
      files: ["**/*.test.ts"],
      ignores: ["**/GoogleSheetsAPI.test.ts"],
      rules: {
        "no-restricted-syntax": [
          "error",
          ...styleSyntax,
          ...requestRecordingSyntax,
        ],
      },
    },
    // The structural utilities do the generic typing that needs `any` (docs/code-style/type-modeling.md).
    {
      files: ["src/**/{Obj,Arr}.ts", "src/**/{Obj,Arr}/**/*.ts"],
      rules: { "@typescript-eslint/no-explicit-any": "off" },
    },
    {
      files: ["src/**/*.ts"],
      ignores: [...platformIgnores, "src/index.ts", "**/*.test.ts"],
      rules: {
        "no-restricted-imports": [
          "error",
          { patterns: [platformImportPattern] },
        ],
        "no-restricted-syntax": [
          "error",
          ...styleSyntax,
          {
            selector:
              "TSQualifiedName[left.type='Identifier'][left.name='GoogleAppsScript']",
            message: platformMessage,
          },
          {
            selector:
              ":matches(ClassDeclaration, ClassExpression)[superClass] > ClassBody > PropertyDefinition[value=null][declare!=true][static!=true]",
            message:
              "A subclass field takes an initializer or declare: under Node's type stripping a bare one resets to undefined after super(), while the Apps Script bundle keeps its value.",
          },
        ],
        "no-restricted-globals": [
          "error",
          ...["SpreadsheetApp", "ScriptApp", "PropertiesService", "Sheets"].map(
            (name) => ({ name, message: platformMessage }),
          ),
        ],
      },
    },
  ];
}

// App code reaches the framework only through its package name, and a relative import never leaves the app's src/.
const appEntryMessage = `App code imports the framework only from "${frameworkPackage}", and "${frameworkPackage}/testing" only from *.test.ts (#140).`;
function appImportPatterns({
  depth,
  isTestingAllowed,
}: {
  depth: number;
  isTestingAllowed: boolean;
}): ImportPattern[] {
  return [
    {
      regex: `^(\\.\\./){${depth + 1}}`,
      message: "A relative import stays inside the app's src/ (#140).",
    },
    {
      regex: `^${frameworkPackage}/${isTestingAllowed ? "(?!testing$)" : ""}`,
      message: appEntryMessage,
    },
    {
      regex: "(^|/)generated/(?!appConfigs(\\.ts)?$)",
      message:
        "Outside generated/, import only generated/appConfigs; the other generated files are its internals.",
    },
  ];
}

interface AppEslintPresetOptions {
  testSetupFiles: string[];
}

// Layered on @byronbroughten/code-style's eslintPreset, which the app spreads first.
export function appEslintPreset({
  testSetupFiles,
}: AppEslintPresetOptions): Linter.Config[] {
  const appImportBlocks = [0, 1, 2, 3, 4, 5].flatMap((depth) => {
    const files = [`src/${"*/".repeat(depth)}*.ts`];
    function restrict({
      isTestingAllowed,
    }: {
      isTestingAllowed: boolean;
    }): Linter.RulesRecord {
      return {
        "no-restricted-imports": [
          "error",
          { patterns: appImportPatterns({ depth, isTestingAllowed }) },
        ],
      };
    }
    return [
      {
        files,
        ignores: ["**/*.test.ts", ...testSetupFiles],
        rules: restrict({ isTestingAllowed: false }),
      },
      {
        files: files.flatMap((glob) => [
          [glob, "**/*.test.ts"],
          ...(depth === 0 ? testSetupFiles : []),
        ]),
        rules: restrict({ isTestingAllowed: true }),
      },
    ];
  });
  return [...sheetsSrcBlocks([]), ...appImportBlocks];
}

// A collaborator sits in a subfolder named after its coordinator class, so a test there is a test of a collaborator.
function noCollaboratorTest(): Rule.RuleModule {
  return {
    meta: {
      type: "suggestion",
      messages: {
        collaborator:
          "Collaborators get no tests of their own: test {{coordinator}} through its public methods, in {{coordinator}}.test.ts beside it (the framework's docs/code-style.md, Class shape).",
      },
    },
    create(context) {
      return {
        Program() {
          const coordinator = coordinatorOf(context.filename);
          if (coordinator === undefined) return;
          context.report({
            loc: { line: 1, column: 0 },
            messageId: "collaborator",
            data: { coordinator },
          });
        },
      };
    },
  };
}

// The class whose same-named subfolder holds the file, when its file beside that folder declares it.
function coordinatorOf(filename: string): string | undefined {
  const folder = dirname(filename);
  const name = basename(folder);
  if (!/^[A-Z]/.test(name)) return undefined;
  const classFile = join(dirname(folder), `${name}.ts`);
  if (!existsSync(classFile)) return undefined;
  const declaresClass = new RegExp(`\\bclass\\s+${name}\\b`);
  return declaresClass.test(readFileSync(classFile, "utf8")) ? name : undefined;
}

function syntaxRuleOf({ selector, message }: SyntaxCheck): Rule.RuleModule {
  return {
    meta: { type: "suggestion", messages: { matched: message } },
    create(context) {
      return {
        [selector](node: Rule.Node) {
          context.report({ node, messageId: "matched" });
        },
      };
    },
  };
}

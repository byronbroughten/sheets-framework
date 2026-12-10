// The sheets-framework subcommands: runs one against the package whose sheets.config.json sits above cwd. See docs/how-it-runs/bin.md.
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import { loadSheetsConfig } from "./sheetsConfig.ts";

const usage = `Usage: sheets-framework <command> [args]
  sync [--send [--confirm <token>]] [--force <table>/<column>/<trait>] [--snapshots <folder>] [--restore-script <name>]
                       plan alterations.ts against the live sheet and refresh
                       the generated files (send the plan with --send; --force
                       sends one stopped trait for this run only);
                       every send writes its snapshot to the folder and
                       prints the undo line naming the script
  configs-diff         summarise how the generated files differ from HEAD; read-only
  chore [name] [--send [--confirm <token>]] [--json] [--snapshots <folder>] [--restore-script <name>]
                       dry-run a chore (or apply it with --send); no name lists them;
                       every send writes its snapshot to the folder and
                       prints the undo line naming the script
  restore <snapshot> [--leave-changed]
                       put a send's snapshot back, each saved column
                       by its column ID, each saved row onto the row
                       holding its row ID, each header and generated
                       emptyValueAllowed the send changed as it was;
                       any one changed since the send stops it,
                       writing nothing,
                       unless --leave-changed restores the rest and
                       leaves those as they are; rows sharing a row
                       ID stop it either way
  probe --fields|--filter|--path ...
                       one read-only Sheets request; no args prints its usage
  setup-auth           mint the Node host's clasp credential

The spreadsheet ID comes only from the nearest sheets.config.json above cwd.`;

const [command, ...argv] = process.argv.slice(2);

switch (command ?? "") {
  case "sync": {
    const { runSync } = await import("./sync.ts");
    await runSync(loadSheetsConfig(), argv);
    break;
  }
  case "configs-diff": {
    const { runConfigsDiff } = await import("./configsDiff.ts");
    runConfigsDiff(loadSheetsConfig());
    break;
  }
  case "chore": {
    const { runChore } = await import("./chore.ts");
    await runChore(loadSheetsConfig(), argv);
    break;
  }
  case "restore": {
    const { runRestore } = await import("./restore.ts");
    await runRestore(loadSheetsConfig(), argv);
    break;
  }
  case "probe": {
    const { runProbe } = await import("./sheetsProbe.ts");
    runProbe(loadSheetsConfig(), argv);
    break;
  }
  case "setup-auth": {
    const script = fileURLToPath(
      new URL("./setup-clasp-run-auth.sh", import.meta.url),
    );
    const { status } = spawnSync("bash", [script, ...argv], {
      stdio: "inherit",
    });
    process.exit(status ?? 1);
    break;
  }
  default:
    console.error(
      command === undefined || command === ""
        ? usage
        : `Unknown command "${command}".\n\n${usage}`,
    );
    process.exit(1);
}

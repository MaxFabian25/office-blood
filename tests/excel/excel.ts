/**
 * Asks real Excel about files, from Linux under Windows. It starts a hidden Excel of its own and never touches one that
 * the user has open. Only a computer with Excel can run this, so CI doesn't.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";

const POWERSHELL =
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
/** Any folder of Windows. Its programs can't start in a folder of Linux. */
const START = "/mnt/c/Windows";

export interface Step {
  /** The file to open, or nothing for an empty workbook. */
  readonly open?: string;
  /** Single cells to look at, such as `Data!B2`. */
  readonly read?: ReadonlyArray<string>;
  /** Whether to give every cell of every sheet. */
  readonly cells?: boolean;
  /** Where Excel saves the workbook. */
  readonly save?: string;
  /** PowerShell that changes the workbook `$wb` first. */
  readonly do?: string;
}

const Sheet = Schema.Struct({
  name: Schema.String,
  used: Schema.String,
  charts: Schema.Finite,
  pivots: Schema.Finite,
  rules: Schema.Finite,
  comments: Schema.Finite,
  sparklines: Schema.Finite,
  shapes: Schema.Finite,
  tables: Schema.Array(
    Schema.Struct({
      name: Schema.String,
      area: Schema.String,
      columns: Schema.Array(Schema.String),
    }),
  ),
});

const Read = Schema.Struct({
  value: Schema.NullOr(
    Schema.Union([Schema.String, Schema.Finite, Schema.Boolean]),
  ),
  text: Schema.String,
  formula: Schema.String,
  formula2: Schema.String,
  format: Schema.String,
  locked: Schema.Boolean,
  array: Schema.Boolean,
  spills: Schema.Boolean,
});

/** Sheet, row and column from 0, the type, the value (a number for an error), and the formula without `=`. */
const Cell = Schema.Tuple([
  Schema.Finite,
  Schema.Finite,
  Schema.Finite,
  Schema.Literals(["none", "number", "bool", "error", "text"]),
  Schema.NullOr(Schema.Union([Schema.String, Schema.Finite, Schema.Boolean])),
  Schema.NullOr(Schema.String),
]);
export type Cell = typeof Cell.Type;
const decodeCell = Schema.decodeUnknownSync(Schema.fromJsonString(Cell), {
  onExcessProperty: "error",
});

const some = Schema.optional;
export const Seen = Schema.Struct({
  /** `normal`, or what Excel had to do instead. */
  load: Schema.NullOr(
    Schema.Literals(["normal", "repair", "refused", "failed"]),
  ),
  why: some(Schema.String),
  line: some(Schema.Finite),
  macros: some(Schema.Boolean),
  slicers: some(Schema.Finite),
  links: some(Schema.Array(Schema.String)),
  names: some(
    Schema.Array(Schema.Struct({ name: Schema.String, refers: Schema.String })),
  ),
  sheets: some(Schema.Array(Sheet)),
  read: some(Schema.Record(Schema.String, Read)),
  did: some(Schema.Array(Schema.Unknown)),
  skipped: some(Schema.Array(Schema.String)),
  cells: some(Schema.Array(Cell)),
});
export type Seen = typeof Seen.Type;

const decodeResult = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      ok: Schema.Boolean,
      error: Schema.NullOr(Schema.String),
      excel: Schema.NullOr(Schema.String),
      steps: Schema.Array(Seen),
      logs: some(Schema.Unknown),
    }),
  ),
  { onExcessProperty: "error" },
);

export async function windows(...args: ReadonlyArray<string>) {
  const child = Bun.spawn([POWERSHELL, "-NoProfile", ...args], {
    cwd: START,
    stdout: "pipe",
    stderr: "pipe",
  });
  const [out, err] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
  ]);
  return { out: out.trim(), err: err.trim(), code: await child.exited };
}

const windowsPath = (file: string) =>
  Bun.spawnSync(["wslpath", "-w", file]).stdout.toString().trim();

export interface Options {
  /** Whether Excel calculates nothing, so that each cell keeps the result from its file. */
  readonly keep?: boolean;
  /** When to give up, in seconds. */
  readonly limit?: number;
}

/** Stops the Excel of one job, and no other. The number of a process can come back, so its name has to fit too. */
const stop = (work: string) =>
  windows(
    "-Command",
    `foreach ($part in @(@("excel.pid", "EXCEL"), @("ps.pid", "powershell"))) {
       $file = Join-Path '${work}' $part[0]
       if (-not (Test-Path -LiteralPath $file)) { continue }
       $p = Get-Process -Id ([int](Get-Content -LiteralPath $file)) -ErrorAction SilentlyContinue
       if ($p -and $p.ProcessName -eq $part[1] -and $p.StartTime -gt (Get-Item -LiteralPath '${work}').CreationTime) { Stop-Process -Id $p.Id -Force; [void]$p.WaitForExit(30000) }
     }`,
  );

/**
 * Deletes what Excel keeps for the user about the files of one job, so that it doesn't offer them the next time that somebody opens it. When a
 * file ends Excel, that is an entry in the settings and a copy of the file. An entry has three names behind 8 bytes, each with its length in front:
 * the file or its copy, a short name or nothing, and the folder of the file. Only an entry with exactly this folder goes, and no other job ever
 * has the same one.
 */
async function forget(work: string) {
  const { err } = await windows(
    "-Command",
    `$key = 'HKCU:\\Software\\Microsoft\\Office\\16.0\\Excel\\Resiliency\\DocumentRecovery'
     if (-not (Test-Path -LiteralPath $key)) { return }
     foreach ($entry in @(Get-ChildItem -LiteralPath $key)) {
       $gone = $false
       # Another job can delete an entry of its own just now.
       try { $values = $entry.GetValueNames() } catch { if (Test-Path -LiteralPath $entry.PSPath) { throw }; continue }
       foreach ($name in $values) {
         $data = $entry.GetValue($name)
         if ($data -isnot [byte[]]) { continue }
         $at = 8
         $names = foreach ($i in 1..3) {
           if ($at + 4 -gt $data.Length) { break }
           $size = 2 * [BitConverter]::ToInt32($data, $at)
           if ($size -lt 0 -or $size -gt $data.Length - $at - 4) { break }
           [Text.Encoding]::Unicode.GetString($data, $at + 4, $size)
           $at += 4 + $size
         }
         if (@($names).Count -ne 3 -or $names[2] -ne '${work}\\') { continue }
         Remove-ItemProperty -LiteralPath $entry.PSPath -Name $name
         $gone = $true
         if ((Split-Path -Parent $names[0]) -eq "$env:APPDATA\\Microsoft\\Excel" -and (Test-Path -LiteralPath $names[0] -PathType Leaf)) { Remove-Item -LiteralPath $names[0] -Force }
       }
       if ($gone -and $entry.ValueCount + $entry.SubKeyCount -eq 0) { Remove-Item -LiteralPath $entry.PSPath }
     }`,
  );
  if (err !== "") console.error(`What Excel kept about ${work} stays: ${err}`);
}

/**
 * What Excel says about each step, in order. All steps share one Excel, which is gone when this returns. When a file ends
 * Excel, the steps after it get another one.
 */
export async function excel(
  steps: ReadonlyArray<Step>,
  options: Options = {},
): Promise<ReadonlyArray<Seen>> {
  const seen = await once(steps, options);
  if (seen.length === 0 || seen.length === steps.length) return seen;
  return [...seen, ...(await excel(steps.slice(seen.length), options))];
}

async function once(
  steps: ReadonlyArray<Step>,
  { keep = false, limit = 600 }: Options,
): Promise<ReadonlyArray<Seen>> {
  const temp = (await windows("-Command", "[IO.Path]::GetTempPath()")).out;
  const root = Bun.spawnSync(["wslpath", "-u", temp]).stdout.toString().trim();
  const work = fs.mkdtempSync(path.join(root, "office-blood-"));
  try {
    const at = (name: string) => windowsPath(work) + "\\" + name;
    const ending = (file: string) => path.extname(file).toLowerCase();
    fs.copyFileSync(
      path.join(import.meta.dirname, "excel.ps1"),
      path.join(work, "excel.ps1"),
    );
    // A script that deletes the log files of the Excel that this one started, for those who have one.
    const logs = process.env["EXCEL_LOGS_SCRIPT"];
    if (logs !== undefined) fs.copyFileSync(logs, path.join(work, "logs.ps1"));
    const job = {
      logs: logs === undefined ? null : at("logs.ps1"),
      keep,
      steps: steps.map((step, i) => {
        const name = `${String(i)}${ending(step.open ?? "")}`;
        if (step.open !== undefined)
          fs.copyFileSync(step.open, path.join(work, name));
        return {
          ...(step.open === undefined ? { new: true } : { open: at(name) }),
          read: step.read ?? null,
          do: step.do ?? null,
          cells: step.cells === true ? at(`${String(i)}.cells`) : null,
          save:
            step.save === undefined
              ? null
              : at(`${String(i)}-saved${ending(step.save)}`),
          format: ending(step.save ?? "") === ".xlsm" ? 52 : 51,
        };
      }),
    };
    fs.writeFileSync(path.join(work, "job.json"), JSON.stringify(job));
    let late = false;
    const timer = setTimeout(() => {
      late = true;
      void stop(windowsPath(work));
    }, limit * 1000);
    const ran = await windows(
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      at("excel.ps1"),
      "-Job",
      at("job.json"),
    );
    clearTimeout(timer);
    if (late) throw new Error(`Excel took more than ${String(limit)} seconds.`);
    const answer = path.join(work, "result.json");
    if (!fs.existsSync(answer))
      throw new Error(`Excel gave no answer. ${ran.out} ${ran.err}`);
    const result = decodeResult(fs.readFileSync(answer, "utf8"));
    if (!result.ok) throw new Error(result.error ?? "Excel stopped.");
    for (const [i, { save }] of steps.entries()) {
      const saved = path.join(work, `${String(i)}-saved${ending(save ?? "")}`);
      if (save !== undefined && fs.existsSync(saved))
        fs.copyFileSync(saved, save);
    }
    return result.steps.map((seen, i) => {
      const file = path.join(work, `${String(i)}.cells`);
      if (!fs.existsSync(file)) return seen;
      return {
        ...seen,
        cells: fs
          .readFileSync(file, "utf8")
          .split("\n")
          .filter(Boolean)
          .map((line) => decodeCell(line)),
      };
    });
  } finally {
    await forget(windowsPath(work));
    fs.rmSync(work, { recursive: true, force: true });
  }
}

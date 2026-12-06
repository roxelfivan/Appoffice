import { spawn } from "node:child_process";

export type OfficeCliResult = {
  ok: boolean;
  stdout: string;
  stderr: string;
  code: number | null;
};

/**
 * Run OfficeCLI if installed on PATH.
 * Phase 1 uses the built-in minimal pptx writer as the reliable default;
 * OfficeCLI is preferred when available for richer path-based edits.
 */
export async function runOfficeCli(
  args: string[],
  options?: { cwd?: string },
): Promise<OfficeCliResult> {
  return new Promise((resolve) => {
    const child = spawn("officecli", args, {
      cwd: options?.cwd,
      shell: process.platform === "win32",
    });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (chunk: Buffer) => {
      stdout += chunk.toString("utf8");
    });
    child.stderr.on("data", (chunk: Buffer) => {
      stderr += chunk.toString("utf8");
    });
    child.on("error", (error) => {
      resolve({
        ok: false,
        stdout,
        stderr: error.message,
        code: null,
      });
    });
    child.on("close", (code) => {
      resolve({ ok: code === 0, stdout, stderr, code });
    });
  });
}

export async function isOfficeCliAvailable(): Promise<boolean> {
  const result = await runOfficeCli(["--version"]);
  return result.ok || result.stdout.length > 0 || result.stderr.length > 0
    ? result.code === 0 || /officecli/i.test(result.stdout + result.stderr)
    : false;
}

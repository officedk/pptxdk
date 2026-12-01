import { spawn } from "node:child_process";
import { existsSync, watch, type FSWatcher } from "node:fs";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";

import { prepareHandbook } from "./prepare-handbook.ts";

const packageRootDefault = resolve(import.meta.dirname, "..");

function createSerializedReloader(
  run: () => Promise<void>,
  debounceMs = 80,
): {
  readonly trigger: () => void;
  readonly dispose: () => void;
} {
  let timer: NodeJS.Timeout | undefined;
  let running = false;
  let rerunQueued = false;
  let disposed = false;

  const execute = async (): Promise<void> => {
    if (disposed) {
      return;
    }
    if (running) {
      rerunQueued = true;
      return;
    }
    running = true;
    try {
      await run();
    } catch (error) {
      process.stderr.write(
        `Handbook sync failed: ${error instanceof Error ? error.message : String(error)}\n`,
      );
    } finally {
      running = false;
      if (rerunQueued && !disposed) {
        rerunQueued = false;
        void execute();
      }
    }
  };

  return {
    trigger() {
      if (disposed) {
        return;
      }
      if (timer !== undefined) {
        clearTimeout(timer);
      }
      timer = setTimeout(() => {
        timer = undefined;
        void execute();
      }, debounceMs);
    },
    dispose() {
      disposed = true;
      if (timer !== undefined) {
        clearTimeout(timer);
        timer = undefined;
      }
    },
  };
}

/**
 * Prepares the temporary VitePress page tree, watches handbook source files
 * for incremental updates, and runs the VitePress development server.
 */
export async function runHandbookDev(
  forwardedArgs: readonly string[] = [],
  packageRoot = packageRootDefault,
): Promise<number> {
  const resolvedRoot = resolve(packageRoot);
  const pagesDir = join(resolvedRoot, "handbook/pages");
  const publicDir = join(resolvedRoot, "handbook/public");

  await prepareHandbook({ packageRoot: resolvedRoot });

  const reloader = createSerializedReloader(async () => {
    const prepared = await prepareHandbook({ packageRoot: resolvedRoot });
    process.stdout.write(
      `Synced ${String(prepared.pages.length)} handbook page(s)\n`,
    );
  });

  const watchers: FSWatcher[] = [
    watch(pagesDir, { recursive: true }, () => {
      reloader.trigger();
    }),
  ];
  if (existsSync(publicDir)) {
    watchers.push(
      watch(publicDir, { recursive: true }, () => {
        reloader.trigger();
      }),
    );
  }

  const normalizedArgs =
    forwardedArgs[0] === "--" ? forwardedArgs.slice(1) : forwardedArgs;

  const command =
    process.platform === "win32"
      ? "pnpm"
      : join(resolvedRoot, "node_modules/.bin/vitepress");
  const commandArgs =
    process.platform === "win32"
      ? ["exec", "vitepress", "dev", "handbook", ...normalizedArgs]
      : ["dev", "handbook", ...normalizedArgs];

  return new Promise((resolveStatus) => {
    const child = spawn(command, commandArgs, {
      cwd: resolvedRoot,
      stdio: "inherit",
    });

    let interruptedBy: NodeJS.Signals | undefined;
    const forwardSignal = (signal: NodeJS.Signals): void => {
      if (child.exitCode === null && child.signalCode === null) {
        interruptedBy = signal;
        child.kill(signal);
      }
    };
    const onSigint = (): void => forwardSignal("SIGINT");
    const onSigterm = (): void => forwardSignal("SIGTERM");

    const cleanup = (): void => {
      process.off("SIGINT", onSigint);
      process.off("SIGTERM", onSigterm);
      reloader.dispose();
      for (const watcher of watchers) {
        watcher.close();
      }
    };

    process.on("SIGINT", onSigint);
    process.on("SIGTERM", onSigterm);

    child.once("error", (error) => {
      cleanup();
      process.stderr.write(
        `Failed to start VitePress dev server: ${error.message}\n`,
      );
      resolveStatus(1);
    });

    child.once("close", (code, signal) => {
      cleanup();
      if (interruptedBy !== undefined) {
        resolveStatus(interruptedBy === "SIGINT" ? 130 : 143);
      } else if (code !== null) {
        resolveStatus(code);
      } else {
        resolveStatus(
          signal === "SIGINT" ? 130 : signal === "SIGTERM" ? 143 : 1,
        );
      }
    });
  });
}

const mainFile = process.argv[1];
if (
  mainFile !== undefined &&
  pathToFileURL(resolve(mainFile)).href === import.meta.url
) {
  process.exitCode = await runHandbookDev(process.argv.slice(2));
}

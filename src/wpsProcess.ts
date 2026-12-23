import { spawn, type ChildProcess, type SpawnOptions } from "node:child_process";
import { formatWindowsCommand } from "./commandLine";
import type { LaunchStatus, WpsLaunchPlan } from "./wpsDiscovery";

export type SpawnFunction = (
  executable: string,
  args: readonly string[],
  options: SpawnOptions
) => ChildProcess;

export interface LaunchProcessOptions {
  /** Called for every state transition, including events after the promise resolves. */
  onStatus?: (status: LaunchStatus) => void;
  log?: (message: string) => void;
  spawn?: SpawnFunction;
  /** Maximum time to wait for Node's "spawn" or "error" event. */
  spawnTimeoutMs?: number;
}

function planDetail(plan: WpsLaunchPlan): string {
  return `启动方式：${plan.description}\n程序：${plan.executable}\n命令：${formatWindowsCommand(plan.executable, plan.args)}`;
}

function describeProcessError(error: NodeJS.ErrnoException, executable: string): string {
  switch (error.code) {
    case "ENOENT":
      return `找不到可执行文件 ${executable}`;
    case "EACCES":
      return `没有权限执行 ${executable}`;
    case "EPERM":
      return `系统禁止执行 ${executable}`;
    default:
      return error.code ? `${error.code}：${error.message}` : error.message;
  }
}

/**
 * Launch WPS without a shell.
 *
 * The returned promise settles on Node's "spawn" or "error" event (or a
 * timeout). A successfully spawned process may exit later; that outcome is
 * reported through onStatus as well, so a non-zero exit code is not lost.
 */
export function launchWpsProcess(
  plan: WpsLaunchPlan,
  options: LaunchProcessOptions = {}
): Promise<LaunchStatus> {
  const onStatus = options.onStatus ?? (() => {});
  const log = options.log ?? (() => {});
  const spawnImpl: SpawnFunction = options.spawn ?? spawn;
  const spawnTimeoutMs = options.spawnTimeoutMs ?? 15000;
  const detail = planDetail(plan);
  const commandLine = formatWindowsCommand(plan.executable, plan.args);

  return new Promise<LaunchStatus>((resolve) => {
    let settled = false;
    let spawnedAt = 0;
    let timedOut = false;

    const emit = (status: LaunchStatus): void => {
      onStatus(status);
      if (!settled) {
        settled = true;
        resolve(status);
      }
    };

    const launching: LaunchStatus = {
      state: "launching",
      message: "正在启动 WPS…",
      detail,
    };
    log(`Launching [${plan.source}]: ${commandLine}`);
    onStatus(launching);

    let child: ChildProcess;
    try {
      child = spawnImpl(plan.executable, plan.args, {
        detached: true,
        stdio: "ignore",
        windowsHide: false,
      });
    } catch (error) {
      const err = error as NodeJS.ErrnoException;
      const message = `WPS 启动失败：${describeProcessError(err, plan.executable)}`;
      log(message);
      emit({ state: "failed", message, detail });
      return;
    }

    const timeout = setTimeout(() => {
      timedOut = true;
      const message = `等待 WPS 启动响应超时（${Math.round(spawnTimeoutMs / 1000)} 秒）。`;
      log(`${message} Command: ${commandLine}`);
      emit({ state: "failed", message, detail });
    }, spawnTimeoutMs);

    child.once("spawn", () => {
      clearTimeout(timeout);
      if (timedOut) {
        log(`WPS process pid=${child.pid ?? "unknown"} spawned after the timeout was reported.`);
        return;
      }
      spawnedAt = Date.now();
      // Do not keep the extension host alive because of the child handle.
      child.unref();
      log(`WPS process spawned: pid=${child.pid ?? "unknown"}`);
      emit({
        state: "started",
        message: `WPS 已启动（PID ${child.pid ?? "未知"}）。`,
        detail,
      });
    });

    child.once("error", (error: NodeJS.ErrnoException) => {
      clearTimeout(timeout);
      if (timedOut) {
        log(`WPS process error after timeout: ${error.message}`);
        return;
      }
      const message = `WPS 启动失败：${describeProcessError(error, plan.executable)}`;
      log(`${message} (${error.code ?? "unknown error"})`);
      emit({ state: "failed", message, detail });
    });

    child.once("exit", (code, signal) => {
      clearTimeout(timeout);
      if (spawnedAt === 0) {
        // A failed spawn reports through "error"; there is no launched process to interpret.
        return;
      }
      const runtimeMs = spawnedAt > 0 ? Date.now() - spawnedAt : 0;
      log(`WPS process pid=${child.pid ?? "unknown"} exited: code=${code ?? "null"} signal=${signal ?? "null"} runtimeMs=${runtimeMs}`);

      let status: LaunchStatus;
      if (signal) {
        status = {
          state: "failed",
          message: `WPS 启动进程被信号 ${signal} 终止，未确认文档已打开。`,
          detail,
        };
      } else if (code === 0) {
        status = {
          state: "completed",
          message:
            runtimeMs < 5000
              ? "WPS 启动进程已正常退出（退出码 0），打开请求已交给 WPS。若窗口未出现，请检查任务栏或 WPS 是否已在运行。"
              : "WPS 进程已正常退出（退出码 0）。",
          detail,
        };
      } else {
        status = {
          state: "failed",
          message: `WPS 启动进程异常退出（退出码 ${code ?? "未知"}），未确认文档已打开。`,
          detail,
        };
      }
      onStatus(status);
    });
  });
}

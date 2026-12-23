import { execFile } from "node:child_process";
import * as path from "node:path";
import { TextDecoder } from "node:util";

export type RegistryReadResult =
  | { ok: true; value: string }
  | { ok: false; reason: "not-found" | "unavailable"; message: string };

export interface RegistryReader {
  /** Read the (Default) value of a registry key. */
  readDefault(key: string): Promise<RegistryReadResult>;
}

interface RegistryCacheEntry {
  expiresAt: number;
  result: RegistryReadResult;
}

/**
 * WPS discovery reads several keys for every launch. Cache results briefly
 * so opening a batch of documents does not start reg.exe for every lookup,
 * while keeping the data fresh enough to notice a WPS upgrade quickly.
 */
export class CachingRegistryReader implements RegistryReader {
  private readonly cache = new Map<string, RegistryCacheEntry>();

  constructor(
    private readonly inner: RegistryReader,
    private readonly ttlMs = 5000,
    private readonly now: () => number = () => Date.now()
  ) {}

  async readDefault(key: string): Promise<RegistryReadResult> {
    const cached = this.cache.get(key);
    if (cached && cached.expiresAt > this.now()) {
      return cached.result;
    }
    const result = await this.inner.readDefault(key);
    // Do not cache a missing reg.exe / timeout: another attempt may succeed.
    if (result.ok || result.reason === "not-found") {
      this.cache.set(key, { expiresAt: this.now() + this.ttlMs, result });
    }
    return result;
  }

  clear(): void {
    this.cache.clear();
  }
}

/**
 * reg.exe writes in the active console code page when its output is
 * redirected. On Chinese Windows that is CP936 (GBK); GB18030 is a superset.
 */
export function decodeRegOutput(data: Buffer): string {
  if (data.length >= 2 && data[0] === 0xff && data[1] === 0xfe) {
    return new TextDecoder("utf-16le").decode(data.subarray(2));
  }
  return new TextDecoder("gb18030").decode(data);
}

/** Extract the data of the "(Default)" line from `reg query KEY /ve` output. */
export function parseRegQueryDefaultOutput(output: string): string | undefined {
  for (const line of output.split(/\r?\n/)) {
    const match = /^\s+(?:\(Default\)|\(默认\))\s+REG_(?:SZ|EXPAND_SZ|MULTI_SZ)\s+(.*)$/i.exec(line);
    if (match) {
      return match[1].replace(/\r$/, "");
    }
  }
  return undefined;
}

export class WindowsRegistryReader implements RegistryReader {
  private readonly regExe: string;

  constructor(regExe?: string) {
    this.regExe =
      regExe ??
      (process.env.SystemRoot ? path.join(process.env.SystemRoot, "System32", "reg.exe") : "reg.exe");
  }

  readDefault(key: string): Promise<RegistryReadResult> {
    return new Promise((resolve) => {
      execFile(
        this.regExe,
        ["query", key, "/ve"],
        { encoding: "buffer", windowsHide: true, timeout: 5000, maxBuffer: 1024 * 1024 },
        (error, stdout, stderr) => {
          if (error) {
            const stderrText = stderr ? decodeRegOutput(stderr).trim() : "";
            const code = (error as NodeJS.ErrnoException).code;
            const unavailable = typeof code === "string" && code !== "1";
            resolve({
              ok: false,
              reason: unavailable ? "unavailable" : "not-found",
              message: stderrText || error.message,
            });
            return;
          }

          const value = parseRegQueryDefaultOutput(decodeRegOutput(stdout));
          if (value === undefined) {
            resolve({ ok: false, reason: "not-found", message: "注册表项没有可读的 (Default) 值。" });
            return;
          }
          resolve({ ok: true, value });
        }
      );
    });
  }
}

import * as path from "node:path";

/** Case-insensitive (Windows) key used to identify launches of the same file. */
export function launchKey(filePath: string): string {
  return path.resolve(filePath).toLowerCase();
}

/**
 * Suppresses repeated launch requests for the same document in a short time
 * window. The entry is created before the async discovery starts, so two
 * panels resolving the same file concurrently cannot both spawn WPS.
 */
export class LaunchDeduplicator {
  private readonly recent = new Map<string, { at: number; detail?: string }>();

  constructor(
    private readonly windowMs = 3000,
    private readonly now: () => number = () => Date.now()
  ) {}

  /** Returns false when this key was already launched recently. */
  tryBegin(key: string): boolean {
    const existing = this.recent.get(key);
    const now = this.now();
    if (existing && now - existing.at < this.windowMs) {
      return false;
    }
    this.recent.set(key, { at: now });
    return true;
  }

  setDetail(key: string, detail: string): void {
    const entry = this.recent.get(key);
    if (entry) {
      entry.detail = detail;
    }
  }

  /** Detail of the recent attempt, if it has progressed far enough to have one. */
  detail(key: string): string | undefined {
    const entry = this.recent.get(key);
    if (!entry) {
      return undefined;
    }
    if (this.now() - entry.at >= this.windowMs) {
      this.recent.delete(key);
      return undefined;
    }
    return entry.detail;
  }

  /** Allow an immediate retry after a failed discovery or launch. */
  forget(key: string): void {
    this.recent.delete(key);
  }
}

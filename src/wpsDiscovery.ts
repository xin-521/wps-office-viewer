import * as fs from "node:fs";
import * as path from "node:path";
import { expandEnvironmentVariables, splitWindowsCommandLine } from "./commandLine";
import type { RegistryReader } from "./winRegistry";
import { CachingRegistryReader, WindowsRegistryReader } from "./winRegistry";

export type WpsModule = "wps" | "et" | "wpp";

interface WpsExtensionInfo {
  /** WPS launcher switch: /wps (Writer), /et (Spreadsheets), /wpp (Presentation). */
  module: WpsModule;
  /** Per-application executable used by older WPS versions. */
  legacyExe: string;
  /** WPS file-association ProgIDs for this format. */
  progIds: readonly string[];
}

const EXTENSION_INFO: Readonly<Record<string, WpsExtensionInfo>> = {
  ".doc": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.Doc.6"] },
  ".docx": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.Docx.6"] },
  ".docm": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.Docm.6"] },
  ".dot": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.Dot.6"] },
  ".dotx": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.Dotx.6"] },
  ".dotm": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.Dotm.6"] },
  ".rtf": { module: "wps", legacyExe: "wps.exe", progIds: ["WPS.RTF.6"] },
  ".wps": { module: "wps", legacyExe: "wps.exe", progIds: ["KWPS.Document.9"] },
  ".wpt": { module: "wps", legacyExe: "wps.exe", progIds: ["KWPS.Template.9"] },
  ".xls": { module: "et", legacyExe: "et.exe", progIds: ["ET.Xls.6"] },
  ".xlsx": { module: "et", legacyExe: "et.exe", progIds: ["ET.Xlsx.6"] },
  ".xlsm": { module: "et", legacyExe: "et.exe", progIds: ["ET.Xlsm.6"] },
  ".xlsb": { module: "et", legacyExe: "et.exe", progIds: ["ET.Xlsb.6"] },
  ".xlt": { module: "et", legacyExe: "et.exe", progIds: ["ET.Xlt.6"] },
  ".xltm": { module: "et", legacyExe: "et.exe", progIds: ["ET.Xlt.6"] },
  ".et": { module: "et", legacyExe: "et.exe", progIds: ["KET.Workbook.9"] },
  ".ett": { module: "et", legacyExe: "et.exe", progIds: ["KET.Template.9"] },
  ".ppt": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.PPT.6"] },
  ".pptx": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.PPTX.6"] },
  ".pptm": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.PPTM.6"] },
  ".pps": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.PPT.6"] },
  ".ppsx": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.PPSX.6"] },
  ".ppsm": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.PPSM.6"] },
  ".pot": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.POT.6"] },
  ".potx": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.POTX.6"] },
  ".potm": { module: "wpp", legacyExe: "wpp.exe", progIds: ["WPP.POTM.6"] },
  ".dps": { module: "wpp", legacyExe: "wpp.exe", progIds: ["KWPP.Presentation.9"] },
  ".dpt": { module: "wpp", legacyExe: "wpp.exe", progIds: ["KWPP.Template.9"] },
};

export const SUPPORTED_WPS_EXTENSIONS: readonly string[] = Object.freeze(Object.keys(EXTENSION_INFO));

export type WpsSource = "configured-path" | "registry-association" | "registry-app-path" | "local-install";

export interface WpsLaunchPlan {
  executable: string;
  args: string[];
  source: WpsSource;
  office6: string;
  /** Short, user-facing description of how this launch command was chosen. */
  description: string;
}

export type LaunchState =
  | "idle"
  | "checking"
  | "launching"
  | "started"
  | "completed"
  | "ready"
  | "duplicate"
  | "failed";

export interface LaunchStatus {
  state: LaunchState;
  message: string;
  detail?: string;
}

export type LaunchPlanResult =
  | { ok: true; plan: WpsLaunchPlan; notes: string[] }
  | { ok: false; message: string; details: string[] };

export interface DiscoveryOptions {
  /** Value of wpsOfficeViewer.wpsOffice6Path. Empty means automatic discovery. */
  configuredPath: string;
  platform?: NodeJS.Platform;
  env?: NodeJS.ProcessEnv;
  registry?: RegistryReader;
  fileExists?: (candidate: string) => boolean;
}

const WPS_EXECUTABLE_NAMES = new Set(["wps.exe", "et.exe", "wpp.exe"]);
const APP_PATH_ROOTS = [
  "HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\App Paths",
  "HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths",
  "HKLM\\SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\App Paths",
];
const APP_PATH_EXECUTABLES = ["wps.exe", "et.exe", "wpp.exe"];
const defaultRegistry: RegistryReader = new CachingRegistryReader(new WindowsRegistryReader());

function defaultFileExists(candidate: string): boolean {
  try {
    return fs.statSync(candidate).isFile();
  } catch {
    return false;
  }
}

function looksLikeWpsProgId(progId: string): boolean {
  const id = progId.trim().toLowerCase();
  return (
    id.startsWith("et.") ||
    id.startsWith("wps.") ||
    id.startsWith("wpp.") ||
    id.startsWith("kwps.") ||
    id.startsWith("ket.") ||
    id.startsWith("kwpp.") ||
    id.includes("kingsoft")
  );
}

/** Modern WPS launchers are all invoked through wps.exe with module switches. */
function officialPlanFromWpsExe(
  wpsExe: string,
  info: WpsExtensionInfo,
  filePath: string,
  source: WpsSource,
  description: string
): WpsLaunchPlan {
  return {
    executable: wpsExe,
    args: ["/prometheus", `/${info.module}`, filePath],
    source,
    office6: path.dirname(wpsExe),
    description,
  };
}

function planFromConfiguredPath(
  configuredPath: string,
  info: WpsExtensionInfo,
  filePath: string,
  fileExists: (candidate: string) => boolean,
  notes: string[]
): WpsLaunchPlan | undefined {
  const trimmed = configuredPath.trim().replace(/^"(.*)"$/, "$1");
  if (!trimmed) {
    return undefined;
  }

  let wpsExe: string | undefined;
  if (path.basename(trimmed).toLowerCase() === "wps.exe" && fileExists(trimmed)) {
    wpsExe = trimmed;
  } else {
    const candidates = [trimmed];
    if (path.basename(trimmed).toLowerCase() !== "office6") {
      candidates.push(path.join(trimmed, "office6"));
    }
    for (const candidate of candidates) {
      const exe = path.join(candidate, "wps.exe");
      if (fileExists(exe)) {
        wpsExe = exe;
        break;
      }
    }
  }

  if (wpsExe) {
    return officialPlanFromWpsExe(wpsExe, info, filePath, "configured-path", "手动配置的 WPS 路径");
  }
  notes.push(`手动配置的 wpsOfficeViewer.wpsOffice6Path 无效：${trimmed}（未找到 wps.exe）。`);
  return undefined;
}

async function planFromAssociationProgId(
  progId: string,
  filePath: string,
  registry: RegistryReader,
  fileExists: (candidate: string) => boolean,
  env: NodeJS.ProcessEnv,
  notes: string[]
): Promise<WpsLaunchPlan | undefined> {
  const key = `HKCR\\${progId}\\shell\\open\\command`;
  const result = await registry.readDefault(key);
  if (!result.ok) {
    notes.push(`注册表 ${key} 不可用：${result.message}`);
    return undefined;
  }

  const expanded = expandEnvironmentVariables(result.value, env);
  const tokens = splitWindowsCommandLine(expanded);
  if (tokens.length === 0) {
    notes.push(`注册表 ${key} 的打开命令为空。`);
    return undefined;
  }

  const executable = tokens[0];
  const executableName = path.basename(executable).toLowerCase();
  if (!WPS_EXECUTABLE_NAMES.has(executableName)) {
    notes.push(`注册表 ${key} 指向的不是 WPS（${executable}）。`);
    return undefined;
  }
  if (!fileExists(executable)) {
    notes.push(`注册表 ${key} 指向的 WPS 程序已不存在：${executable}`);
    return undefined;
  }

  const rawArgs = tokens.slice(1);
  const usesPlaceholder = rawArgs.some((arg) => /%1|%L/i.test(arg));
  const args = rawArgs.map((arg) => arg.replace(/%1|%L/gi, filePath));
  // Some associations put no placeholder in the command; append the file as
  // the final argument in that case.
  if (!usesPlaceholder) {
    args.push(filePath);
  }

  return {
    executable,
    args,
    source: "registry-association",
    office6: path.dirname(executable),
    description: `注册表文件关联（${progId}）`,
  };
}

async function planFromRegistryAssociation(
  ext: string,
  info: WpsExtensionInfo,
  filePath: string,
  registry: RegistryReader,
  fileExists: (candidate: string) => boolean,
  env: NodeJS.ProcessEnv,
  notes: string[]
): Promise<WpsLaunchPlan | undefined> {
  // Prefer the registered WPS ProgIDs for this format. This still works if
  // the user has chosen another app as the default handler for the extension.
  const candidates: string[] = [];
  const defaultProgId = await registry.readDefault(`HKCR\\${ext}`);
  if (defaultProgId.ok && looksLikeWpsProgId(defaultProgId.value)) {
    candidates.push(defaultProgId.value.trim());
  }
  for (const progId of info.progIds) {
    if (!candidates.some((item) => item.toLowerCase() === progId.toLowerCase())) {
      candidates.push(progId);
    }
  }

  for (const progId of candidates) {
    const plan = await planFromAssociationProgId(progId, filePath, registry, fileExists, env, notes);
    if (plan) {
      return plan;
    }
  }
  return undefined;
}

function resolveRegisteredExecutable(
  rawValue: string,
  env: NodeJS.ProcessEnv,
  fileExists: (candidate: string) => boolean
): string | undefined {
  const expanded = expandEnvironmentVariables(rawValue.trim(), env).trim();
  // App Paths values are usually a bare path, which may be unquoted and
  // contain spaces. Try the whole value before falling back to tokenizing.
  const unquoted = expanded.replace(/^"(.*)"$/, "$1");
  if (fileExists(unquoted)) {
    return unquoted;
  }
  const tokens = splitWindowsCommandLine(expanded);
  if (tokens.length > 0 && fileExists(tokens[0])) {
    return tokens[0];
  }
  return undefined;
}

async function planFromRegistryAppPaths(
  info: WpsExtensionInfo,
  filePath: string,
  registry: RegistryReader,
  fileExists: (candidate: string) => boolean,
  env: NodeJS.ProcessEnv,
  notes: string[]
): Promise<WpsLaunchPlan | undefined> {
  for (const root of APP_PATH_ROOTS) {
    for (const executableName of APP_PATH_EXECUTABLES) {
      const key = `${root}\\${executableName}`;
      const result = await registry.readDefault(key);
      if (!result.ok) {
        continue;
      }
      const executable = resolveRegisteredExecutable(result.value, env, fileExists);
      if (!executable) {
        notes.push(`注册表 App Paths 的 ${executableName} 指向不存在的程序：${result.value}`);
        continue;
      }
      const base = path.basename(executable).toLowerCase();
      if (base === "wps.exe") {
        return officialPlanFromWpsExe(
          executable,
          info,
          filePath,
          "registry-app-path",
          `注册表 App Paths（${executableName}）`
        );
      }
      if (base === info.legacyExe) {
        return {
          executable,
          args: [filePath],
          source: "registry-app-path",
          office6: path.dirname(executable),
          description: `注册表 App Paths（${executableName}）`,
        };
      }
      notes.push(`注册表 App Paths 的 ${executableName} 指向了不匹配的程序：${executable}`);
    }
  }
  return undefined;
}

function planFromLocalInstall(
  info: WpsExtensionInfo,
  filePath: string,
  env: NodeJS.ProcessEnv,
  fileExists: (candidate: string) => boolean,
  notes: string[]
): WpsLaunchPlan | undefined {
  const local = env.LOCALAPPDATA;
  if (!local) {
    return undefined;
  }
  const root = path.join(local, "Kingsoft", "WPS Office");

  let best: { executable: string; mtime: number } | undefined;
  try {
    for (const entry of fs.readdirSync(root, { withFileTypes: true })) {
      if (!entry.isDirectory()) {
        continue;
      }
      const executable = path.join(root, entry.name, "office6", "wps.exe");
      if (!fileExists(executable)) {
        continue;
      }
      try {
        const mtime = fs.statSync(path.dirname(executable)).mtimeMs;
        if (!best || mtime > best.mtime) {
          best = { executable, mtime };
        }
      } catch {
        // The directory may have disappeared during a WPS upgrade.
      }
    }
  } catch {
    // Fall through to the diagnostic below.
  }

  if (best) {
    return officialPlanFromWpsExe(
      best.executable,
      info,
      filePath,
      "local-install",
      "常见安装目录（%LOCALAPPDATA%\\Kingsoft\\WPS Office）"
    );
  }
  notes.push(`常见安装目录中未找到 WPS：${root}`);
  return undefined;
}

/**
 * Resolve how to open filePath with WPS.
 *
 * Order: Windows registry file association, registry App Paths, explicit
 * fallback setting, then the local %LOCALAPPDATA% installation directory.
 * Registry data is preferred because it always follows the currently active
 * WPS version, including after an in-place upgrade.
 */
export async function resolveWpsLaunchPlan(
  filePath: string,
  options: DiscoveryOptions
): Promise<LaunchPlanResult> {
  const details: string[] = [];
  const ext = path.extname(filePath).toLowerCase();
  const info = EXTENSION_INFO[ext];
  if (!info) {
    return {
      ok: false,
      message: `不支持的文件类型：${ext || "（无扩展名）"}。支持：${SUPPORTED_WPS_EXTENSIONS.join(" ")}`,
      details,
    };
  }

  const platform = options.platform ?? process.platform;
  if (platform !== "win32") {
    return { ok: false, message: "WPS 启动器目前仅支持 Windows。", details };
  }
  const env = options.env ?? process.env;
  const fileExists = options.fileExists ?? defaultFileExists;
  if (!fileExists(filePath)) {
    return { ok: false, message: `文件不存在或不是普通文件：${filePath}`, details };
  }

  const configuredPlan = planFromConfiguredPath(
    options.configuredPath ?? "",
    info,
    filePath,
    fileExists,
    details
  );

  const registry = options.registry ?? defaultRegistry;
  const associationPlan = await planFromRegistryAssociation(
    ext,
    info,
    filePath,
    registry,
    fileExists,
    env,
    details
  );
  if (associationPlan) {
    return { ok: true, plan: associationPlan, notes: details };
  }

  const appPathPlan = await planFromRegistryAppPaths(info, filePath, registry, fileExists, env, details);
  if (appPathPlan) {
    return { ok: true, plan: appPathPlan, notes: details };
  }

  if (configuredPlan) {
    return { ok: true, plan: configuredPlan, notes: details };
  }

  const localPlan = planFromLocalInstall(info, filePath, env, fileExists, details);
  if (localPlan) {
    return { ok: true, plan: localPlan, notes: details };
  }

  return {
    ok: false,
    message:
      "未找到可用的 WPS。请确认已安装 WPS，或点击“选择 WPS 安装目录”指定包含 office6 的目录。",
    details,
  };
}

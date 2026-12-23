import * as assert from "node:assert/strict";
import { EventEmitter } from "node:events";
import * as path from "node:path";
import test from "node:test";
import type { ChildProcess, SpawnOptions } from "node:child_process";
import {
  expandEnvironmentVariables,
  formatWindowsCommand,
  quoteWindowsArgument,
  splitWindowsCommandLine,
} from "../commandLine";
import type { RegistryReadResult, RegistryReader } from "../winRegistry";
import { CachingRegistryReader, parseRegQueryDefaultOutput } from "../winRegistry";
import type { LaunchStatus, WpsLaunchPlan } from "../wpsDiscovery";
import { SUPPORTED_WPS_EXTENSIONS, resolveWpsLaunchPlan } from "../wpsDiscovery";
import type { SpawnFunction } from "../wpsProcess";
import { launchWpsProcess } from "../wpsProcess";
import { LaunchDeduplicator, launchKey } from "../launchDeduplicator";

class FakeRegistry implements RegistryReader {
  constructor(private readonly values: ReadonlyMap<string, string>) {}

  async readDefault(key: string): Promise<RegistryReadResult> {
    const value = this.values.get(key);
    return value === undefined
      ? { ok: false, reason: "not-found", message: "not found" }
      : { ok: true, value };
  }
}

function registry(entries: Record<string, string>): FakeRegistry {
  return new FakeRegistry(new Map(Object.entries(entries)));
}

test("splitWindowsCommandLine respects quotes, backslashes and tabs", () => {
  assert.deepEqual(
    splitWindowsCommandLine('"D:\\Program Files\\WPS Office\\office6\\wps.exe" /prometheus /et "%1"'),
    ["D:\\Program Files\\WPS Office\\office6\\wps.exe", "/prometheus", "/et", "%1"]
  );
  assert.deepEqual(splitWindowsCommandLine("a\\\"b c"), ['a"b', "c"]);
  assert.deepEqual(splitWindowsCommandLine('"" "a b" c\\d'), ["", "a b", "c\\d"]);
  assert.deepEqual(splitWindowsCommandLine("one\ttwo"), ["one", "two"]);
});

test("formatWindowsCommand quotes paths with spaces and round-trips", () => {
  const exe = "D:\\Program Files\\WPS Office\\wps.exe";
  const args = ["/et", "C:\\票据\\a b & c.xlsx"];
  const command = formatWindowsCommand(exe, args);
  assert.deepEqual(splitWindowsCommandLine(command), [exe, ...args]);
  for (const value of ['a"b', "trailing\\", "a b\\", ""]) {
    assert.equal(splitWindowsCommandLine(quoteWindowsArgument(value))[0], value);
  }
});

test("expandEnvironmentVariables leaves unknown placeholders untouched", () => {
  assert.equal(
    expandEnvironmentVariables('"%LOCALAPPDATA%\\Kingsoft\\WPS Office\\%1"', {
      LOCALAPPDATA: "D:\\Users\\me\\AppData\\Local",
    }),
    '"D:\\Users\\me\\AppData\\Local\\Kingsoft\\WPS Office\\%1"'
  );
});

test("parseRegQueryDefaultOutput reads the default REG_SZ value", () => {
  const output =
    "\r\nHKEY_CLASSES_ROOT\\ET.Xls.6\\shell\\open\\command\r\n" +
    '    (Default)    REG_SZ    "D:\\WPS Office\\office6\\wps.exe" /prometheus /et "%1"\r\n\r\n';
  assert.equal(
    parseRegQueryDefaultOutput(output),
    '"D:\\WPS Office\\office6\\wps.exe" /prometheus /et "%1"'
  );
  assert.equal(parseRegQueryDefaultOutput("no default value here"), undefined);
});

test("registry association discovers WPS and uses its official command", async () => {
  const exe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
  const file = "D:\\票据\\2026年12月.xlsx";
  const fake = registry({
    "HKCR\\.xlsx": "ET.Xlsx.6",
    "HKCR\\ET.Xlsx.6\\shell\\open\\command": `"${exe}" /prometheus /et "%1"`,
  });

  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: "",
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: (candidate) => candidate === exe || candidate === file,
  });

  assert.equal(result.ok, true);
  if (result.ok) {
    assert.equal(result.plan.source, "registry-association");
    assert.equal(result.plan.executable, exe);
    assert.deepEqual(result.plan.args, ["/prometheus", "/et", file]);
    assert.equal(result.plan.office6, path.dirname(exe));
    assert.match(result.plan.description, /ET\.Xlsx\.6/);
  }
});

test("known WPS ProgID still works when the default handler is another app", async () => {
  const exe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
  const file = "D:\\票据\\report.docx";
  const fake = registry({
    "HKCR\\.docx": "Word.Document.12",
    "HKCR\\WPS.Docx.6\\shell\\open\\command": `"${exe}" /prometheus /wps "%1"`,
  });

  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: "",
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: (candidate) => candidate === exe || candidate === file,
  });

  assert.equal(result.ok, true);
  if (result.ok) {
    assert.equal(result.plan.source, "registry-association");
    assert.deepEqual(result.plan.args, ["/prometheus", "/wps", file]);
  }
});

test("configured office6 path is used as a fallback with official switches", async () => {
  const office6 = "D:\\Tools\\WPS\\office6";
  const exe = path.join(office6, "wps.exe");
  const file = "D:\\票据\\book.xlsx";
  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: `"${office6}"`,
    platform: "win32",
    env: {},
    registry: registry({}),
    fileExists: (candidate) => candidate === exe || candidate === file,
  });

  assert.equal(result.ok, true);
  if (result.ok) {
    assert.equal(result.plan.source, "configured-path");
    assert.deepEqual(result.plan.args, ["/prometheus", "/et", file]);
  }
});

test("a valid registry association wins over the manual version-specific fallback path", async () => {
  const registryExe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
  const fallbackOffice6 = "D:\\Old\\WPS\\12.1.0.29161\\office6";
  const fallbackExe = path.join(fallbackOffice6, "wps.exe");
  const file = "D:\\票据\\book.xlsx";
  const fake = registry({
    "HKCR\\.xlsx": "ET.Xlsx.6",
    "HKCR\\ET.Xlsx.6\\shell\\open\\command": `"${registryExe}" /prometheus /et "%1"`,
  });

  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: fallbackOffice6,
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: (candidate) => candidate === registryExe || candidate === fallbackExe || candidate === file,
  });

  assert.equal(result.ok, true);
  if (result.ok) {
    assert.equal(result.plan.source, "registry-association");
    assert.equal(result.plan.executable, registryExe);
  }
});

test("invalid configured path is reported and registry discovery is still used", async () => {
  const exe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
  const file = "D:\\票据\\2026年12月.xlsx";
  const fake = registry({
    "HKCR\\.xlsx": "ET.Xlsx.6",
    "HKCR\\ET.Xlsx.6\\shell\\open\\command": `"${exe}" /prometheus /et "%1"`,
  });

  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: "C:\\已经卸载的旧版本\\office6",
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: (candidate) => candidate === exe || candidate === file,
  });

  assert.equal(result.ok, true);
  if (result.ok) {
    assert.equal(result.plan.source, "registry-association");
    assert.ok(result.notes.some((note) => note.includes("手动配置") && note.includes("无效")));
  }
});

test("registry App Paths is the second fallback and handles unquoted paths with spaces", async () => {
  const exe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
  const file = "D:\\票据\\letter.docx";
  const fake = registry({
    "HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\wps.exe": exe,
  });

  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: "",
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: (candidate) => candidate === exe || candidate === file,
  });

  assert.equal(result.ok, true);
  if (result.ok) {
    assert.equal(result.plan.source, "registry-app-path");
    assert.equal(result.plan.executable, exe);
    assert.deepEqual(result.plan.args, ["/prometheus", "/wps", file]);
  }
});

test("missing WPS returns an actionable failure with diagnostics", async () => {
  const file = "D:\\票据\\missing.xls";
  const result = await resolveWpsLaunchPlan(file, {
    configuredPath: "",
    platform: "win32",
    env: {},
    registry: registry({}),
    fileExists: (candidate) => candidate === file,
  });

  assert.equal(result.ok, false);
  if (!result.ok) {
    assert.match(result.message, /未找到可用的 WPS/);
    assert.ok(result.details.length > 0);
  }
});

test("unsupported extensions and missing files fail before touching the registry", async () => {
  const fake = registry({});
  const unsupported = await resolveWpsLaunchPlan("D:\\票据\\a.txt", {
    configuredPath: "",
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: () => true,
  });
  assert.equal(unsupported.ok, false);
  if (!unsupported.ok) {
    assert.match(unsupported.message, /不支持的文件类型/);
  }

  const missing = await resolveWpsLaunchPlan("D:\\票据\\missing.xlsx", {
    configuredPath: "",
    platform: "win32",
    env: {},
    registry: fake,
    fileExists: () => false,
  });
  assert.equal(missing.ok, false);
  if (!missing.ok) {
    assert.match(missing.message, /文件不存在/);
  }
});

test("non-Windows platforms fail with a clear message", async () => {
  const result = await resolveWpsLaunchPlan("D:\\票据\\book.xlsx", {
    configuredPath: "D:\\WPS\\office6",
    platform: "linux",
    env: {},
    registry: registry({}),
    fileExists: () => true,
  });
  assert.equal(result.ok, false);
  if (!result.ok) {
    assert.match(result.message, /仅支持 Windows/);
  }
});

test("new WPS-native, macro and template formats are mapped to the right module", async () => {
  for (const ext of [".wps", ".wpt", ".et", ".ett", ".dps", ".dpt", ".docm", ".xlsm", ".pptm"]) {
    assert.ok(SUPPORTED_WPS_EXTENSIONS.includes(ext), `missing ${ext}`);
  }

  const nativeCases: Array<{ ext: string; progId: string; module: string }> = [
    { ext: ".wps", progId: "KWPS.Document.9", module: "wps" },
    { ext: ".et", progId: "KET.Workbook.9", module: "et" },
    { ext: ".dps", progId: "KWPP.Presentation.9", module: "wpp" },
  ];
  for (const { ext, progId, module } of nativeCases) {
    const exe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
    const file = `D:\\票据\\sample${ext}`;
    const fake = registry({
      [`HKCR\\${ext}`]: progId,
      [`HKCR\\${progId}\\shell\\open\\command`]: `"${exe}" /prometheus /${module} "%1"`,
    });
    const result = await resolveWpsLaunchPlan(file, {
      configuredPath: "",
      platform: "win32",
      env: {},
      registry: fake,
      fileExists: (candidate) => candidate === exe || candidate === file,
    });
    assert.equal(result.ok, true, `${ext} should resolve`);
    if (result.ok) {
      assert.equal(result.plan.source, "registry-association");
      assert.deepEqual(result.plan.args, ["/prometheus", `/${module}`, file]);
    }
  }
});

test("known macro/template ProgIDs work even when the default handler is not WPS", async () => {
  const exe = "D:\\Apps\\WPS Office\\office6\\wps.exe";
  const cases: Array<{ ext: string; progId: string; module: string }> = [
    { ext: ".docm", progId: "WPS.Docm.6", module: "wps" },
    { ext: ".dotx", progId: "WPS.Dotx.6", module: "wps" },
    { ext: ".xlsm", progId: "ET.Xlsm.6", module: "et" },
    { ext: ".xlsb", progId: "ET.Xlsb.6", module: "et" },
    { ext: ".pptm", progId: "WPP.PPTM.6", module: "wpp" },
  ];
  for (const { ext, progId, module } of cases) {
    const file = `D:\\票据\\sample${ext}`;
    const fake = registry({
      [`HKCR\\${ext}`]: "SomeOtherApp.File",
      [`HKCR\\${progId}\\shell\\open\\command`]: `"${exe}" /prometheus /${module} "%1"`,
    });
    const result = await resolveWpsLaunchPlan(file, {
      configuredPath: "",
      platform: "win32",
      env: {},
      registry: fake,
      fileExists: (candidate) => candidate === exe || candidate === file,
    });
    assert.equal(result.ok, true, `${ext} should resolve`);
    if (result.ok) {
      assert.deepEqual(result.plan.args, ["/prometheus", `/${module}`, file]);
    }
  }
});

test("CachingRegistryReader caches hits and misses for the TTL and skips unavailable errors", async () => {
  let now = 1000;
  let calls = 0;
  const inner: RegistryReader = {
    async readDefault() {
      calls++;
      if (calls === 1) {
        return { ok: true, value: "first" };
      }
      if (calls === 2) {
        return { ok: false, reason: "not-found", message: "missing" };
      }
      return { ok: false, reason: "unavailable", message: "timeout" };
    },
  };
  const cached = new CachingRegistryReader(inner, 5000, () => now);

  assert.deepEqual(await cached.readDefault("k"), { ok: true, value: "first" });
  assert.deepEqual(await cached.readDefault("k"), { ok: true, value: "first" });
  assert.equal(calls, 1);

  now += 5001;
  assert.equal((await cached.readDefault("k")).ok, false);
  assert.equal((await cached.readDefault("k")).ok, false);
  assert.equal(calls, 2);

  now += 5001;
  assert.equal((await cached.readDefault("k")).ok, false);
  assert.equal(calls, 3);
  // "unavailable" is not cached.
  assert.equal((await cached.readDefault("k")).ok, false);
  assert.equal(calls, 4);

  cached.clear();
  await cached.readDefault("k");
  assert.equal(calls, 5);
});

test("LaunchDeduplicator suppresses rapid duplicate launches and forgets failures", () => {
  let now = 1000;
  const gate = new LaunchDeduplicator(3000, () => now);
  const key = launchKey("D:\\票据\\BOOK.xlsx");
  const sameKeyDifferentCase = launchKey("d:\\票据\\book.xlsx");
  assert.equal(key, sameKeyDifferentCase);

  assert.equal(gate.tryBegin(key), true);
  assert.equal(gate.tryBegin(sameKeyDifferentCase), false);
  assert.equal(gate.detail(key), undefined);
  gate.setDetail(key, "command");
  assert.equal(gate.detail(key), "command");

  now += 2999;
  assert.equal(gate.tryBegin(key), false);
  now += 1;
  assert.equal(gate.tryBegin(key), true);
  gate.forget(key);
  assert.equal(gate.tryBegin(key), true);
});

const samplePlan: WpsLaunchPlan = {
  executable: "D:\\Apps\\WPS Office\\office6\\wps.exe",
  args: ["/prometheus", "/et", "D:\\票据\\book.xlsx"],
  source: "registry-association",
  office6: "D:\\Apps\\WPS Office\\office6",
  description: "注册表文件关联（ET.Xlsx.6）",
};

class FakeChild extends EventEmitter {
  pid: number | undefined = 4242;
  unref(): void {}
}

test("launch reports started on spawn and later reports a non-zero exit", async () => {
  const child = new FakeChild();
  const statuses: LaunchStatus[] = [];
  let captured: { exe: string; args: readonly string[]; options: SpawnOptions } | undefined;
  const fakeSpawn: SpawnFunction = (exe, args, options) => {
    captured = { exe, args, options };
    return child as unknown as ChildProcess;
  };

  const pending = launchWpsProcess(samplePlan, { spawn: fakeSpawn, onStatus: (s) => statuses.push(s) });
  assert.deepEqual(statuses.map((s) => s.state), ["launching"]);

  child.emit("spawn");
  const result = await pending;
  assert.equal(result.state, "started");
  assert.match(result.message, /4242/);
  assert.deepEqual(statuses.map((s) => s.state), ["launching", "started"]);
  assert.equal(captured?.exe, samplePlan.executable);
  assert.deepEqual(captured?.args, samplePlan.args);
  assert.equal(captured?.options.detached, true);
  assert.equal(captured?.options.stdio, "ignore");

  child.emit("exit", 1, null);
  assert.equal(statuses.at(-1)?.state, "failed");
  assert.match(statuses.at(-1)?.message ?? "", /退出码 1/);
});

test("launch reports spawn errors with their real code", async () => {
  const child = new FakeChild();
  child.pid = undefined;
  const pending = launchWpsProcess(samplePlan, {
    spawn: (() => child as unknown as ChildProcess) as SpawnFunction,
  });
  child.emit("error", Object.assign(new Error("spawn wps.exe ENOENT"), { code: "ENOENT" }));
  const result = await pending;
  assert.equal(result.state, "failed");
  assert.match(result.message, /找不到可执行文件/);
  assert.ok(result.message.includes(samplePlan.executable));
});

test("a zero exit after spawn is reported as a completed hand-off", async () => {
  const child = new FakeChild();
  const statuses: LaunchStatus[] = [];
  const pending = launchWpsProcess(samplePlan, {
    spawn: (() => child as unknown as ChildProcess) as SpawnFunction,
    onStatus: (s) => statuses.push(s),
  });
  child.emit("spawn");
  await pending;
  child.emit("exit", 0, null);
  assert.equal(statuses.at(-1)?.state, "completed");
  assert.match(statuses.at(-1)?.message ?? "", /打开请求已交给 WPS/);
});

test("launch reports a spawn timeout and synchronous spawn exceptions", async () => {
  const child = new FakeChild();
  const timedOut = await launchWpsProcess(samplePlan, {
    spawn: (() => child as unknown as ChildProcess) as SpawnFunction,
    spawnTimeoutMs: 20,
  });
  assert.equal(timedOut.state, "failed");
  assert.match(timedOut.message, /超时/);

  const denied = await launchWpsProcess(samplePlan, {
    spawn: () => {
      throw Object.assign(new Error("permission denied"), { code: "EACCES" });
    },
  });
  assert.equal(denied.state, "failed");
  assert.match(denied.message, /没有权限执行/);
});

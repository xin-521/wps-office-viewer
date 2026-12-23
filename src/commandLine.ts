/**
 * Parse a Windows command line using the same quoting rules as
 * CommandLineToArgvW / the MSVC CRT.
 *
 * Registry "open command" values are command lines (not argv arrays), so we
 * need to understand quotes and backslash escaping before passing an argv
 * array to child_process.spawn (which does not run a shell).
 */
export function splitWindowsCommandLine(commandLine: string): string[] {
  const args: string[] = [];
  let current = "";
  let inQuotes = false;
  let inToken = false;
  let index = 0;

  while (index < commandLine.length) {
    const ch = commandLine[index];

    if (ch === '"') {
      inQuotes = !inQuotes;
      inToken = true;
      index++;
      continue;
    }

    if (ch === "\\") {
      let backslashes = 0;
      while (index < commandLine.length && commandLine[index] === "\\") {
        backslashes++;
        index++;
      }

      if (commandLine[index] === '"') {
        current += "\\".repeat(Math.floor(backslashes / 2));
        if (backslashes % 2 === 1) {
          // An odd number of backslashes escapes the quote itself.
          current += '"';
          index++;
        }
        // For an even count, leave the quote for the next iteration so it
        // can toggle quoting state.
      } else {
        current += "\\".repeat(backslashes);
      }
      inToken = true;
      continue;
    }

    if (!inQuotes && (ch === " " || ch === "\t")) {
      if (inToken) {
        args.push(current);
        current = "";
        inToken = false;
      }
      index++;
      continue;
    }

    current += ch;
    inToken = true;
    index++;
  }

  if (inToken) {
    args.push(current);
  }

  return args;
}

/** Quote one argument so that parsing it with splitWindowsCommandLine round-trips. */
export function quoteWindowsArgument(argument: string): string {
  if (argument.length === 0) {
    return '""';
  }
  if (!/[\s"]/.test(argument)) {
    return argument;
  }

  let result = '"';
  let backslashes = 0;
  for (const ch of argument) {
    if (ch === "\\") {
      backslashes++;
    } else if (ch === '"') {
      result += "\\".repeat(backslashes * 2 + 1) + '"';
      backslashes = 0;
    } else {
      result += "\\".repeat(backslashes) + ch;
      backslashes = 0;
    }
  }
  return result + "\\".repeat(backslashes * 2) + '"';
}

/** Human-readable command for logs and the status panel. */
export function formatWindowsCommand(executable: string, args: readonly string[]): string {
  return [executable, ...args].map(quoteWindowsArgument).join(" ");
}

/**
 * Expand %VAR% references. Unknown variables (including the registry's
 * %1 / %L file placeholders) are left untouched.
 */
export function expandEnvironmentVariables(value: string, env: NodeJS.ProcessEnv): string {
  return value.replace(/%([^%]+)%/g, (whole, rawName: string) => {
    const target = rawName.toLowerCase();
    for (const [name, envValue] of Object.entries(env)) {
      if (name.toLowerCase() === target && envValue !== undefined) {
        return envValue;
      }
    }
    return whole;
  });
}

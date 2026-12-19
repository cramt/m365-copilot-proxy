// Run by env-flags.test.ts in a process of its own: a test cannot close the
// stderr of the process that runs it. Loads log.ts as the proxy does when it
// starts, which reads M365_TRACE, M365_DEBUG and M365_LOG_STDOUT from the
// environment, and then reads one more on/off variable.
import { registerHooks } from "node:module";

// The sources import each other as "./name.js"; before a build that file is "./name.ts".
registerHooks({
  resolve(specifier, context, next) {
    const source = specifier.startsWith("./") && specifier.endsWith(".js") && context.parentURL?.endsWith(".ts");
    return next(source ? `${specifier.slice(0, -3)}.ts` : specifier, context);
  },
});

// A failed write through process.stderr ends the process on a later tick, and
// console.error ignores the first failed write only. So the two warnings are
// 100 ms apart, and the last line runs 100 ms after the second.
const later = () => new Promise((resolve) => setTimeout(resolve, 100));

const { createLogger } = await import("../log.ts");
const { envFlag } = await import("../env-flags.ts");
await later();
envFlag("M365_FIXTURE_FLAG", false, { M365_FIXTURE_FLAG: "maybe" });
await later();
createLogger("fixture").info("reached the last line");

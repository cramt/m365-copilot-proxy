#!/usr/bin/env node
import { main } from "./main.js";

// The `m365-copilot-api` binary. Exits explicitly: the in-process proxy and the sign-in
// can leave sockets and timers open after the command is done.

const ac = new AbortController();
let interrupted = 0;
process.on("SIGINT", () => {
  if (++interrupted > 1) process.exit(130);
  process.stderr.write("\nm365-copilot-api: stopping (a run on Cowork/Code goes on on the server; Ctrl-C again to quit now)\n");
  ac.abort();
});

const code = await main(process.argv.slice(2), undefined, { signal: ac.signal });
await new Promise<void>((resolve) => process.stdout.write("", () => resolve()));
process.exit(interrupted ? 130 : code);

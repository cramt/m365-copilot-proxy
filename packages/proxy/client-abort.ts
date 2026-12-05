import type { IncomingMessage, ServerResponse } from "node:http";

/**
 * An AbortSignal that fires when the client hangs up before its response is
 * finished, so a long M365 turn gets cancelled (Stop frame) instead of running
 * on. A keep-alive socket closing after a completed response doesn't count.
 */
export function clientAbortSignal(node: { req: IncomingMessage; res?: ServerResponse }): AbortSignal {
  const ac = new AbortController();
  const { req, res } = node;
  if (res) {
    let finished = false;
    res.once("finish", () => { finished = true; });
    const maybeAbort = () => { if (!finished && !res.writableEnded) ac.abort(); };
    req.once("close", maybeAbort);
    res.once("close", maybeAbort);
  }
  return ac.signal;
}

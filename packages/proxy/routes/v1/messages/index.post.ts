import { MessagesRequest, RequestBodyError, anthropicError, handleMessages, readRequestJson } from "@m365-copilot/proxy-lib";
import { clientAbortSignal } from "../../../client-abort";
import { pool } from "../../../server-pool";

// The Anthropic Messages API, for Claude Code (ANTHROPIC_BASE_URL) without copilot-api in between.
export default defineEventHandler(async (event) => {
  const req = event.node.req;
  let body: MessagesRequest;
  try {
    body = MessagesRequest.parse(await readRequestJson(req, req.headers["content-length"]));
  } catch (err: any) {
    const status = err instanceof RequestBodyError ? err.status : 400;
    const res = anthropicError(status, err.message);
    if (status > 400) res.headers.set("Connection", "close");
    return res;
  }
  return handleMessages(body, pool, { signal: clientAbortSignal(event.node), userAgent: req.headers["user-agent"] });
});

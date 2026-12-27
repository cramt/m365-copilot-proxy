import { RequestBodyError, ResponsesRequest, handleResponses, readRequestJson } from "@m365-copilot/proxy-lib";
import { clientAbortSignal } from "../../client-abort";
import { pool } from "../../server-pool";

// The OpenAI Responses API, for Codex (wire_api = "responses") without copilot-api in between.
export default defineEventHandler(async (event) => {
  const req = event.node.req;
  let body: ResponsesRequest;
  try {
    body = ResponsesRequest.parse(await readRequestJson(req, req.headers["content-length"]));
  } catch (err: any) {
    const status = err instanceof RequestBodyError ? err.status : 400;
    return new Response(
      JSON.stringify({ error: { message: err.message, type: "invalid_request_error" } }),
      { status, headers: { "Content-Type": "application/json", ...(status > 400 && { Connection: "close" }) } },
    );
  }
  return handleResponses(body, pool, { signal: clientAbortSignal(event.node), userAgent: req.headers["user-agent"] });
});

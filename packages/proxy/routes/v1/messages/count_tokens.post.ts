import { MessagesRequest, RequestBodyError, anthropicError, countTokens, readRequestJson } from "@m365-copilot/proxy-lib";

// An estimate (4 UTF-8 bytes a token), as the chat handler counts.
export default defineEventHandler(async (event) => {
  const req = event.node.req;
  try {
    const body = MessagesRequest.parse(await readRequestJson(req, req.headers["content-length"]));
    return { input_tokens: countTokens(body) };
  } catch (err: any) {
    const status = err instanceof RequestBodyError ? err.status : 400;
    const res = anthropicError(status, err.message);
    if (status > 400) res.headers.set("Connection", "close");
    return res;
  }
});

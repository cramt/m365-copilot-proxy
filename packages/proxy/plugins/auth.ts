import { enabledBackends, enabledOfficeAgents, getToken, trackOfficeAgentChats, trackRuntimeConversations } from "@m365-copilot/core";

/**
 * Authenticate against M365 once, at server startup. A failure here throws and
 * aborts boot — the equivalent of the old binary's `process.exit(1)` on auth
 * failure, so the server never comes up half-broken.
 *
 * With Cowork or Code enabled, the proxy then lists the runtime conversations it
 * opens, and deletes the ones a proxy that's no longer running left in the
 * user's Copilot sidebar (core aether.ts), in the background. With an Office
 * app's backend enabled it does the same for the chats its turns leave in the
 * user's Copilot history (core office-agent.ts).
 */
export default defineNitroPlugin(async () => {
  console.log("Authenticating...");
  try {
    await getToken();
  } catch (err: any) {
    console.error(`Auth failed: ${err.message}`);
    throw err;
  }
  console.log("Authentication succeeded");
  if (enabledBackends().some((b) => b === "cowork" || b === "code")) {
    void trackRuntimeConversations().then((n) => {
      if (n > 0) console.log(`Deleted ${n} Cowork/Code conversation(s) an earlier proxy left`);
    }).catch((err: any) => {
      console.error(`Failed to clean up Cowork/Code conversations: ${err?.message ?? err}`);
    });
  }
  const apps = enabledOfficeAgents();
  if (apps.length > 0) {
    void trackOfficeAgentChats(apps).then((n) => {
      if (n > 0) console.log(`Deleted ${n} chat(s) of the Office apps' agents an earlier proxy left in Copilot history`);
    }).catch((err: any) => {
      console.error(`Failed to clean up the chats of the Office apps' agents in Copilot history: ${err?.message ?? err}`);
    });
  }
});

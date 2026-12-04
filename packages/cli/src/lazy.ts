// The proxy's packages load in seconds (MSAL alone takes 3–4 s on Windows), so
// commands that don't talk to M365 (help, --usage, install-skill, most dry runs)
// never import them; the rest do on first use.

type Core = typeof import("@m365-copilot/core");
type ProxyLib = typeof import("@m365-copilot/proxy-lib");

let core: Promise<Core> | null = null;
let proxyLib: Promise<ProxyLib> | null = null;

export function loadCore(): Promise<Core> {
  return (core ??= import("@m365-copilot/core"));
}

export function loadProxyLib(): Promise<ProxyLib> {
  return (proxyLib ??= import("@m365-copilot/proxy-lib"));
}

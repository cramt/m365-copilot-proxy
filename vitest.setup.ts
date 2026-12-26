// Offline tests set their own options. Clear shell overrides before modules
// read them at import time, but keep the caller's settings for test:live.
if (process.env.M365_LIVE !== "1") {
  for (const key of Object.keys(process.env)) {
    if (key.startsWith("M365_")) delete process.env[key];
  }
}

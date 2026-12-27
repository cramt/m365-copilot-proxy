// The account's turn budget (core turn-budget.ts) for a script that sends turns of its own.

import { TurnBudgetHold, awaitTurnBudget, budgetConfig, decide, proxyBudgetStatus } from "../packages/core/dist/index.mjs";

/** The exit status of a script that the turn budget let send no turn (sysexits' EX_TEMPFAIL: try again later). */
export const EXIT_HELD = 75;

/**
 * With M365_AVOID_THROTTLING=1, wait until the account's turn budget has room for one turn, as a turn
 * of the proxy does, and say first how long that is. Resolves false, with the reason said, when it is
 * longer than a request of the proxy's may wait (M365_BUDGET_MAX_WAIT_MIN; a throttle that still
 * holds, usually): a turn sent then would be throttled. Without the variable it resolves true at once.
 */
export async function turnMayGo(say = console.error) {
  const cfg = budgetConfig();
  if (!cfg.enabled) return true;
  const now = Date.now();
  const d = decide(proxyBudgetStatus(now, cfg), 1, now, cfg);
  if (!d.ok && d.waitMs <= cfg.maxWaitMin * 60_000) say(`Waiting about ${Math.ceil(d.waitMs / 60_000)} min for the account's turn budget (${d.reason})`);
  try {
    await awaitTurnBudget({ cfg });
    return true;
  } catch (error) {
    if (!(error instanceof TurnBudgetHold)) throw error;
    say(`No turn sent: ${error.message}`);
    return false;
  }
}

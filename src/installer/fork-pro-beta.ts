/**
 * VBA fork: upstream's CodeGraph Pro beta signup is turned off.
 *
 * Upstream offers a one-time waitlist signup at the end of `codegraph install`
 * and after `codegraph upgrade` (installer/beta-signup.ts), which POSTs the
 * email to getcodegraph.com. The fork never shows that invitation and never
 * contacts that host. Upstream's module stays untouched so future syncs merge
 * cleanly; both call sites go through this single gate instead of calling
 * `maybeOfferBetaSignup` directly.
 */
import type { BetaSignupDeps } from './beta-signup';

/** The fork's one switch for the Pro beta signup. */
export const FORK_DISABLES_PRO_BETA = true;

type Offer = (deps: BetaSignupDeps) => Promise<void>;

/**
 * The install/upgrade hook. Does nothing while the fork disables the beta;
 * otherwise runs upstream's offer (`offer` is injectable for tests).
 */
export async function offerProBetaUnlessForkDisabled(
  source: NonNullable<BetaSignupDeps['source']>,
  offer?: Offer,
): Promise<void> {
  if (FORK_DISABLES_PRO_BETA) return;
  const run = offer ?? (await import('./beta-signup')).maybeOfferBetaSignup;
  await run({ source });
}

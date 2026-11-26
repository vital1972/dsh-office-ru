/**
 * Plugin settings shared by the host and the settings page: defaults and the
 * tolerant reader for the Loader entry config. No schemastery here so the
 * browser bundle stays small.
 */
/** The Loader entry id (settings namespace); see cordis.patch.yml. */
export const ENTRY_ID = 'copylee-office';
export const DEFAULTS = {
    suite: 'auto',
    silent: false,
    follow: true,
    typing: true,
    card: true,
    finalCheck: true,
    preferLive: true,
    showOnOpen: true,
    renderWidth: 1100,
};
/** Unwrap `.volatile()` refs (`{ get() }`) and fall back to defaults for bad values. */
export function resolveConfig(raw) {
    const out = {};
    if (raw !== null && typeof raw === 'object') {
        for (const [key, value] of Object.entries(raw)) {
            out[key] = value !== null && typeof value === 'object' && typeof value.get === 'function'
                ? value.get()
                : value;
        }
    }
    const width = out.renderWidth;
    return {
        suite: out.suite === 'office' || out.suite === 'wps' ? out.suite : DEFAULTS.suite,
        silent: typeof out.silent === 'boolean' ? out.silent : DEFAULTS.silent,
        follow: typeof out.follow === 'boolean' ? out.follow : DEFAULTS.follow,
        typing: typeof out.typing === 'boolean' ? out.typing : DEFAULTS.typing,
        card: typeof out.card === 'boolean' ? out.card : DEFAULTS.card,
        finalCheck: typeof out.finalCheck === 'boolean' ? out.finalCheck : DEFAULTS.finalCheck,
        preferLive: typeof out.preferLive === 'boolean' ? out.preferLive : DEFAULTS.preferLive,
        showOnOpen: typeof out.showOnOpen === 'boolean' ? out.showOnOpen : DEFAULTS.showOnOpen,
        renderWidth: typeof width === 'number' && Number.isFinite(width) ? Math.min(2000, Math.max(600, Math.round(width))) : DEFAULTS.renderWidth,
    };
}
//# sourceMappingURL=settings.js.map
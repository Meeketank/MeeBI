// Links in cells, report buttons and chart points come from the workbook, so they are
// untrusted text. Only ordinary web, mail and phone links open; anything else (javascript:,
// data:, file:, vbscript:, blob: and unknown schemes) is refused.

const ALLOWED = /^(https?:|mailto:|tel:)$/i;

/**
 * The address to open for a link written in a workbook, or null when it is not safe to open.
 * A bare "example.com/page" is read as https://.
 */
export function safeExternalUrl(raw: string | null | undefined): string | null {
  const text = String(raw ?? '').trim();
  if (!text) return null;
  // control characters and spaces hide schemes ("java\tscript:"): browsers strip them, so must we
  // eslint-disable-next-line no-control-regex
  const clean = text.replace(/[\u0000-\u001f\u007f\s]+/g, '');
  const hasScheme = /^[a-z][a-z0-9+.-]*:/i.test(clean);
  const candidate = hasScheme ? clean : `https://${clean.replace(/^\/+/, '')}`;
  let url: URL;
  try { url = new URL(candidate); } catch { return null; }
  if (!ALLOWED.test(url.protocol)) return null;
  if ((url.protocol === 'http:' || url.protocol === 'https:') && !url.hostname) return null;
  return url.href;
}

const inDesktopApp = () => typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;

/**
 * Hand a checked link to the system: the browser opens web links in a new tab and mailto: in the
 * mail app. Inside the desktop app the window can't do either (a mailto: link there goes nowhere),
 * so the app's native open_external command passes it to Windows instead.
 */
export function launchUrl(url: string): void {
  if (inDesktopApp()) {
    void import('@tauri-apps/api/core')
      .then(({ invoke }) => invoke('open_external', { url }))
      .catch(() => { window.open(url, '_blank', 'noopener,noreferrer'); });
    return;
  }
  if (/^(mailto|tel):/i.test(url)) {
    // a hidden link click hands the address to the mail (or phone) app without leaving MeeBI
    const a = document.createElement('a');
    a.href = url;
    a.rel = 'noopener noreferrer';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    a.remove();
    return;
  }
  window.open(url, '_blank', 'noopener,noreferrer');
}

/** Open a workbook link in a new tab, without giving the page access back to MeeBI. False when refused. */
export function openExternal(raw: string | null | undefined): boolean {
  const url = safeExternalUrl(raw);
  if (!url) return false;
  launchUrl(url);
  return true;
}

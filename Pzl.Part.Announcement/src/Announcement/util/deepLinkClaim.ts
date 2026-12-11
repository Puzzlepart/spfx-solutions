/**
 * The web part and the banner can both be on the page a deep link opens, and
 * both open the announcement of the link. The one that has the announcement
 * first opens it, and the other does nothing. They are in separate bundles,
 * so the claims are kept on `window`.
 *
 * Why the banner opens deep links too: SharePoint loads a web part only when
 * it comes near the visible part of the page. A web part in the right column
 * ends up below the other columns on a small screen, and is not loaded before
 * the user scrolls down to it. The banner is loaded on every page.
 */

/**
 * Identifies one request to open an announcement, so it is opened once:
 *
 * - The page was loaded with a deep link: `pageLoadRequest(id)`.
 * - Teams showed the page again with a deep link: the `load` message event,
 *   which the web part and the banner receive as the same object.
 */
export type DeepLinkRequest = string | object

/**
 * A request to open an announcement in its details dialog
 */
export interface IAnnouncementLink {
  /**
   * ID of the announcement
   */
  id: string
  /**
   * Identifies the request, see `DeepLinkRequest`
   */
  request: DeepLinkRequest
  /**
   * Read the list again first: the page has been kept alive (Teams), so the
   * announcements it read may be old
   */
  reload?: boolean
}

const WINDOW_KEY = '__pzlAnnouncementDeepLinks'

interface IClaims {
  keys: Record<string, true>
  objects: WeakSet<object>
}

function claims(): IClaims {
  const w = window as any
  if (!w[WINDOW_KEY]) w[WINDOW_KEY] = { keys: {}, objects: new WeakSet<object>() }
  return w[WINDOW_KEY]
}

/**
 * The request for a deep link the page was loaded with. A page load opens an
 * announcement once: the web part does not open it again when it is loaded
 * later, after the user has closed the banner's dialog.
 *
 * @param id ID of the announcement
 */
export function pageLoadRequest(id: string): string {
  return `load:${id}`
}

/**
 * Claims the right to open the announcement for a request. Returns `true` to
 * the first caller and `false` after that. Call it when the announcement has
 * been found and is about to be opened.
 *
 * @param request The request, see `DeepLinkRequest`
 */
export function claimDeepLink(request: DeepLinkRequest): boolean {
  if (request === null || request === undefined) return false
  const { keys, objects } = claims()
  if (typeof request === 'object') {
    if (objects.has(request)) return false
    objects.add(request)
    return true
  }
  if (keys[request]) return false
  keys[request] = true
  return true
}

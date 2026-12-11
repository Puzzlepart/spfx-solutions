/**
 * Checks that the user can open a page before the customizer sends the Teams
 * tab to it. A page the user cannot open ends on `AccessDenied.aspx` or a
 * "not found" page. Those are not modern pages, so neither SharePoint nor the
 * customizer answers the `load` message Teams sends when the user clicks the
 * next notification (see `teamsLoad.ts`): Teams waits, warns that the app has
 * problems, and the tab keeps showing the page the user could not open.
 * Kept free of SPFx imports, like `pageDeepLink.ts`.
 */

/**
 * - `allowed`: the user can read the page.
 * - `denied`: SharePoint refused (401/403).
 * - `missing`: the page does not exist, or is hidden from the user by item permissions.
 * - `unknown`: not checked or no clear answer. The customizer navigates as before.
 */
export type PageAccess = 'allowed' | 'denied' | 'missing' | 'unknown'

/**
 * How long the check may take before the customizer navigates without it (ms)
 */
export const ACCESS_CHECK_TIMEOUT_MS = 5000

/**
 * The part of the URL path SharePoint pages live under. The library's URL is
 * `SitePages` whatever the site's language.
 */
const SITE_PAGES = '/sitepages/'

/**
 * Single quote, doubled inside the quoted path of the REST call
 */
const QUOTE = String.fromCharCode(39)

/**
 * Returns the decoded path of a server-relative URL (no query or fragment)
 *
 * @param url Server-relative URL, e.g. `/sites/x/SitePages/News.aspx?app=portals`
 */
export function getPagePath(url: string): string {
  const pathname = new URL(url, 'https://localhost').pathname
  try {
    return decodeURIComponent(pathname)
  } catch {
    return pathname
  }
}

/**
 * Returns the REST URL that reads whether the page exists, on the site the
 * page belongs to: the path before `/SitePages/`. Returns `null` for a page
 * outside a `SitePages` library, which is not checked.
 *
 * @param path Decoded server-relative path of the page
 */
export function getAccessCheckUrl(path: string): string | null {
  const index = path.toLowerCase().indexOf(SITE_PAGES)
  if (index === -1) return null
  const web = path.substring(0, index)
  const alias = encodeURIComponent(QUOTE + path.split(QUOTE).join(QUOTE + QUOTE) + QUOTE)
  return `${web}/_api/web/GetFileByServerRelativePath(decodedurl=@p)?@p=${alias}&$select=Exists`
}

/**
 * Asks SharePoint whether the user can read the page. Never rejects: on a
 * network error, an unexpected answer or a timeout the result is `unknown`.
 *
 * @param url Server-relative URL of the page
 * @param fetchFn `fetch` (replaced in tests)
 * @param timeoutMs How long to wait for SharePoint
 */
export async function checkPageAccess(
  url: string,
  fetchFn: typeof fetch = (input, init) => fetch(input, init),
  timeoutMs: number = ACCESS_CHECK_TIMEOUT_MS
): Promise<PageAccess> {
  const checkUrl = getAccessCheckUrl(getPagePath(url))
  if (!checkUrl) return 'unknown'

  const check = async (): Promise<PageAccess> => {
    try {
      const response = await fetchFn(checkUrl, {
        credentials: 'same-origin',
        headers: { Accept: 'application/json;odata=nometadata' }
      })
      if (response.status === 401 || response.status === 403) return 'denied'
      if (response.status === 404) return 'missing'
      if (!response.ok) return 'unknown'
      const body = await response.json()
      if (body?.Exists === true) return 'allowed'
      return body?.Exists === false ? 'missing' : 'unknown'
    } catch {
      return 'unknown'
    }
  }

  let timer: ReturnType<typeof setTimeout> | undefined
  const timeout = new Promise<PageAccess>((resolve) => {
    timer = setTimeout(() => resolve('unknown'), timeoutMs)
  })
  try {
    return await Promise.race([check(), timeout])
  } finally {
    clearTimeout(timer)
  }
}

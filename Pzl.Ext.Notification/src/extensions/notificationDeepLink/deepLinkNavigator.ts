import { checkPageAccess, PageAccess } from './pageAccess'
import { removeNotice, showNotice } from './notice'

/**
 * What the navigator does; replaced in tests
 */
export interface IDeepLinkNavigatorDependencies {
  /** Checks whether the user can open the page */
  check: (url: string) => Promise<PageAccess>
  /** Navigates the tab */
  go: (url: string) => void
  /** Tells the user why the page was not opened */
  notify: (access: PageAccess) => void
  /** Removes that message */
  clear: () => void
}

const browserDependencies: IDeepLinkNavigatorDependencies = {
  check: (url) => checkPageAccess(url),
  go: (url) => window.location.replace(url),
  notify: showNotice,
  clear: removeNotice
}

/**
 * Returns the function the customizer opens the page of a notification with.
 * The page is opened when the user may read it, or when that cannot be
 * found out. Otherwise the tab stays where it is and the user gets a message,
 * so Teams can still show the next notification in the tab.
 *
 * Only the latest notification counts: when the user clicks another one
 * while the check runs, the first is not opened. `null` means that the latest
 * notification needs no navigation (an announcement on the current page).
 *
 * @param dependencies What the navigator does (defaults to the browser)
 */
export function createDeepLinkNavigator(
  dependencies: IDeepLinkNavigatorDependencies = browserDependencies
): (url: string | null) => Promise<void> {
  const { check, go, notify, clear } = dependencies
  let latest = 0
  return async (url) => {
    const request = ++latest
    clear()
    if (!url) return
    const access = await check(url)
    if (request !== latest) return
    if (access === 'denied' || access === 'missing') {
      notify(access)
      return
    }
    go(url)
  }
}

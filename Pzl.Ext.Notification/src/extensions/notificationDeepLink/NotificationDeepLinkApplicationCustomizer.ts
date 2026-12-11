import { BaseApplicationCustomizer } from '@microsoft/sp-application-base'
import { getPageRedirectUrl } from './pageDeepLink'
import { redirectOnTeamsLoad } from './teamsLoad'
import { createDeepLinkNavigator } from './deepLinkNavigator'

/**
 * The customizer has no properties. The custom action is registered with an
 * empty `ClientSideComponentProperties`.
 */
export type INotificationDeepLinkApplicationCustomizerProperties = Record<string, never>

/**
 * Sends the user to the page a `?driftsmelding=page:<url>` deep link points to
 * (news notifications from the Teams notification service). The notification
 * opens the intranet home page in the Teams tab; an application customizer
 * runs as soon as the page's SPFx components load, regardless of layout, so
 * the redirect starts before the content is shown.
 *
 * `driftsmelding:<id>` deep links (open an announcement) are left to the
 * Driftsmeldinger web part and banner, which own the dialog.
 *
 * Teams keeps the page alive when the tab is opened again (another notification
 * in the activity feed) and sends a `load` message instead of loading it, so
 * the customizer also listens for that message, see `teamsLoad.ts`.
 *
 * Before it navigates, the customizer checks that the user can open the page
 * (`pageAccess.ts`). If not, the user stays on the page and gets a message:
 * on `AccessDenied.aspx` nobody would answer Teams when the user clicks the
 * next notification, and the tab would be stuck.
 */
export default class NotificationDeepLinkApplicationCustomizer extends BaseApplicationCustomizer<INotificationDeepLinkApplicationCustomizerProperties> {
  private _stopListening?: () => void

  public onInit(): Promise<void> {
    const open = createDeepLinkNavigator()
    const url = getPageRedirectUrl()
    if (url) open(url).catch(() => undefined)
    this._stopListening = redirectOnTeamsLoad((next) => {
      open(next).catch(() => undefined)
    })
    return Promise.resolve()
  }

  protected onDispose(): void {
    this._stopListening?.()
  }
}

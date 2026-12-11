import * as React from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Log } from '@microsoft/sp-core-library'
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base'
import { getPageLocation, IBannerTargeting, isTargeted } from './targeting'
import { findAnnouncementIdInUrl } from '../../Announcement/util/getFocusedAnnouncementId'
import { onTeamsLoad } from '../../Announcement/util/teamsLoad'
import { IAnnouncementLink, pageLoadRequest } from '../../Announcement/util/deepLinkClaim'
import type { IBannerListOptions } from './loadBanner'
import type { IAnnouncementBannerProps } from './components/AnnouncementBanner'

const LOG_SOURCE = 'AnnouncementBannerApplicationCustomizer'

/**
 * Marker on `window` set by the first instance that shows the banner on a
 * page. A site can be registered both tenant-wide and with its own custom
 * action; the second instance then does nothing instead of rendering twice.
 */
const INSTANCE_MARKER = '__pzlAnnouncementBanner'

/**
 * Properties of the custom action (`ClientSideComponentProperties`), see
 * `Templates/BannerCustomAction.xml` and the Tenant Wide Extensions row (README).
 * All are optional, but with no targeting (`siteUrls`, `hubSiteUrls` or
 * `everywhere`) the banner is shown nowhere.
 */
export interface IAnnouncementBannerApplicationCustomizerProperties
  extends IBannerTargeting, IBannerListOptions {
  /**
   * Site that hosts the announcement list. Defaults to the current web, so a
   * site-level registration on the intranet needs nothing; a tenant-wide
   * registration points this at the intranet site.
   */
  listSiteUrl?: string
  /**
   * Title of the announcement list. Defaults to "Driftsmeldinger".
   */
  listTitle?: string
  /**
   * Filter announcements on the list's audience targeting column
   */
  targetAudience?: boolean
  /**
   * Fields shown in the details dialog, keyed by internal name (`true` =
   * visible). Defaults to the web part's default fields for the details dialog.
   */
  popoverFields?: Record<string, boolean>
}

/**
 * Shows the active announcements marked "Vis som banner" (`PzlShowAsBanner`)
 * as message bars in the page's top placeholder. Each banner can be dismissed
 * (remembered in localStorage until the announcement changes) and clicked to
 * open a dialog with the same details dialog as the web part.
 *
 * The entry bundle only decides whether the page is targeted (`siteUrls`,
 * `hubSiteUrls`, `everywhere`), synchronously from the page context. On a
 * targeted page the list code is loaded and the list read; the UI bundle is
 * loaded only when there is something to show. Pages outside the targeting
 * pay for this file alone, which is what makes a tenant-wide registration
 * affordable.
 *
 * The banner also opens the announcement of a deep link (`?driftsmelding=<id>`,
 * which is how a Teams notification opens the page) in the details dialog.
 * SharePoint loads a web part only when it comes near the visible part of the
 * page, so a web part further down the page (the right column on a small
 * screen) does not open it before the user scrolls down. Whichever of the two
 * finds the announcement first opens it, see `claimDeepLink`.
 */
export default class AnnouncementBannerApplicationCustomizer extends BaseApplicationCustomizer<IAnnouncementBannerApplicationCustomizerProperties> {
  private _placeholder: PlaceholderContent | undefined
  private _props: IAnnouncementBannerProps | undefined
  private _root: Root | undefined
  /**
   * The element `_root` renders in
   */
  private _rootElement: HTMLElement | undefined
  /**
   * Element of its own at the end of the page, for the dialog of a deep link
   * when the page has no top placeholder
   */
  private _fallback: HTMLElement | undefined
  /**
   * The latest deep link to open
   */
  private _link: IAnnouncementLink | undefined
  private _stopListening: (() => void) | undefined

  public async onInit(): Promise<void> {
    try {
      const page = getPageLocation(this.context.pageContext)
      if (!isTargeted(this.properties, page)) {
        Log.verbose(LOG_SOURCE, `Not targeted: ${page.webUrl}`)
        return
      }
      const w = window as any
      if (w[INSTANCE_MARKER]) {
        Log.info(LOG_SOURCE, 'Another registration already shows the banner on this page')
        return
      }
      w[INSTANCE_MARKER] = true

      // Teams keeps the page alive and sends a `load` message when the user
      // clicks another notification, see `teamsLoad.ts`
      this._stopListening = onTeamsLoad((contentUrl, event) => {
        const id = findAnnouncementIdInUrl(contentUrl)
        if (id) this._show({ id, request: event, reload: true }).catch(() => undefined)
      })

      const id = findAnnouncementIdInUrl(window.location.href)
      await this._show(id ? { id, request: pageLoadRequest(id) } : undefined)
    } catch (error) {
      Log.warn(LOG_SOURCE, `Banner not shown: ${error}`)
    }
  }

  /**
   * Shows the banner and opens the announcement of a deep link. Reads the
   * list the first time there is something to show.
   *
   * @param link Deep link to open
   */
  private async _show(link?: IAnnouncementLink): Promise<void> {
    try {
      if (link) this._link = link
      if (!this._props) {
        const { loadBanner } = await import(
          /* webpackChunkName: 'announcement-banner-data' */ './loadBanner'
        )
        const props = await loadBanner(this.context, this.properties, link?.id)
        if (!props) return
        // Another call may have read the list in the meantime
        if (!this._props) {
          this._props = props
          this.context.placeholderProvider.changedEvent.add(this, this._render)
        }
      }
      this._render()
    } catch (error) {
      Log.warn(LOG_SOURCE, `Banner not shown: ${error}`)
    }
  }

  /**
   * The element to render in: the top placeholder, or, when the page has
   * none and there is a deep link to open, an element at the end of the page
   * that holds the dialog only
   */
  private _getContainer(): HTMLElement | undefined {
    if (!this._placeholder) {
      this._placeholder = this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top, {
        onDispose: () => this._dispose()
      })
    }
    if (this._placeholder) return this._placeholder.domElement
    if (!this._link) return undefined
    if (!this._fallback) {
      this._fallback = document.createElement('div')
      document.body.appendChild(this._fallback)
    }
    return this._fallback
  }

  private _render(): void {
    if (!this._props) return
    const element = this._getContainer()
    if (!element) {
      Log.warn(LOG_SOURCE, 'The top placeholder is not available on this page')
      return
    }
    import(/* webpackChunkName: 'announcement-banner-ui' */ './components/AnnouncementBanner')
      .then(({ AnnouncementBanner }) => {
        // The placeholder may have been disposed while the UI bundle loaded
        if ((this._placeholder?.domElement ?? this._fallback) !== element) return
        if (this._root && this._rootElement !== element) this._unmount()
        if (element !== this._fallback) this._removeFallback()
        if (!this._root) {
          this._root = createRoot(element)
          this._rootElement = element
        }
        this._root.render(
          React.createElement(AnnouncementBanner, {
            ...this._props,
            link: this._link,
            dialogOnly: element === this._fallback
          })
        )
      })
      .catch((error) => Log.warn(LOG_SOURCE, `Could not render the banner: ${error}`))
  }

  private _unmount(): void {
    this._root?.unmount()
    this._root = undefined
    this._rootElement = undefined
  }

  private _removeFallback(): void {
    this._fallback?.remove()
    this._fallback = undefined
  }

  private _dispose(): void {
    this._unmount()
    this._placeholder = undefined
  }

  protected onDispose(): void {
    this._stopListening?.()
    this._dispose()
    this._removeFallback()
    const w = window as any
    if (w[INSTANCE_MARKER]) delete w[INSTANCE_MARKER]
  }
}

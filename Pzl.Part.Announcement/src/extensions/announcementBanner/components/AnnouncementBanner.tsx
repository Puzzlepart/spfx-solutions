import React, { FC, Suspense, useEffect, useState } from 'react'
import {
  Button,
  FluentProvider,
  IdPrefixProvider,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  MessageBarTitle,
  useId,
  webLightTheme
} from '@fluentui/react-components'
import { CalendarClock20Regular, DismissRegular, Pin16Filled } from '@fluentui/react-icons'
import { format } from '@fluentui/react'
import strings from 'AnnouncementStrings'
import { IAnnouncement, IListField } from '../../../Announcement/components/types'
import { AnnouncementDialog } from '../../../Announcement/components/AnnouncementDialog'
import type { IAnnouncementEditor } from '../../../Announcement/components/AnnouncementDialogs'
import {
  notifyAnnouncementChanged,
  onAnnouncementChanged
} from '../../../Announcement/util/announcementChanged'
import { htmlToText } from '../../../Announcement/util/fieldValue'
import { getIntent } from '../../../Announcement/components/intent'
import { StatusBadge } from '../../../Announcement/components/StatusBadge'
import { claimDeepLink, IAnnouncementLink } from '../../../Announcement/util/deepLinkClaim'
import { useDismissedBanners } from './useDismissedBanners'
import styles from './AnnouncementBanner.module.scss'

export interface IAnnouncementBannerProps {
  /**
   * Active announcements the user may see, pinned first. Those marked "show
   * as banner" are shown; the others are opened only from a deep link.
   */
  announcements: IAnnouncement[]
  /**
   * Fields shown in the details dialog, in order
   */
  fields: IListField[]
  /**
   * Set for users who may edit the list: the dialog gets «Handlinger og varsling»
   */
  editor?: IAnnouncementEditor
  /**
   * Reads the announcements again (after a change)
   */
  reload?: () => Promise<IAnnouncement[]>
  /**
   * Deep link to open: a Teams notification, or `?driftsmelding=<id>` on the
   * page address. Opened in the details dialog unless the web part on the page
   * has opened it already. A new object opens the announcement again.
   */
  link?: IAnnouncementLink
  /**
   * Show the dialog only, no message bars: the page has no top placeholder
   */
  dialogOnly?: boolean
}

/**
 * The dialogs with the editor functions (form, date picker, people picker).
 * Fetched only for users who may edit the list, when they open a banner.
 */
const AnnouncementDialogs = React.lazy(() =>
  import(
    /* webpackChunkName: 'announcement-banner-editor' */ '../../../Announcement/components/AnnouncementDialogs'
  ).then((module) => ({ default: module.AnnouncementDialogs }))
)

/**
 * Identifies the banner when it tells the web part on the page about a change
 */
const PART_ID = 'announcement-banner'

/**
 * Maximum length of the content preview shown in the banner
 */
const PREVIEW_LENGTH = 160

function preview(content: string): string {
  const text = htmlToText(content ?? '')
  return text.length > PREVIEW_LENGTH ? `${text.substring(0, PREVIEW_LENGTH - 1)}…` : text
}

/**
 * Message bars at the top of the page, one per announcement. Colour and icon
 * follow the announcement's level and status (see `getIntent`): a resolved
 * announcement is green. Editing an announcement (for example marking it as
 * resolved) changes `Modified`, so a dismissed banner is shown once more. Click opens
 * the same details dialog as the web part, with «Handlinger og varsling» for users who
 * may edit the list; the close button dismisses the banner for this user.
 *
 * The banner also opens the announcement of a deep link (`link`), marked as
 * banner or not, so it is shown at once wherever the web part is on the page.
 */
export const AnnouncementBanner: FC<IAnnouncementBannerProps> = (props) => {
  const { fields, editor, reload, link, dialogOnly } = props
  const fluentProviderId = useId('fp-announcement-banner')
  const [announcements, setAnnouncements] = useState(props.announcements)
  const banners = announcements.filter((announcement) => announcement.showAsBanner)
  const { isDismissed, dismiss } = useDismissedBanners(banners)
  const [openId, setOpenId] = useState<string>(null)

  /**
   * Reads the announcements again; the banners are shown as they were on failure
   *
   * @returns The announcements read
   */
  const refresh = async (): Promise<IAnnouncement[]> => {
    if (!reload) return announcements
    const next = await reload()
    setAnnouncements(next)
    return next
  }

  // Open the announcement of a deep link, unless the web part has opened it
  useEffect(() => {
    if (!link) return
    const open = (list: IAnnouncement[]): void => {
      if (list.some((announcement) => announcement.id === link.id) && claimDeepLink(link.request)) {
        setOpenId(link.id)
      }
    }
    if (link.reload) {
      refresh().then(open, () => open(announcements))
    } else {
      open(announcements)
    }
  }, [link])

  // Read the list again when the web part on the page has changed an announcement
  useEffect(
    () =>
      onAnnouncementChanged(PART_ID, () => {
        refresh().catch(() => undefined)
      }),
    []
  )

  const onChanged = async () => {
    await refresh()
    notifyAnnouncementChanged(PART_ID)
  }

  const visible = dialogOnly ? [] : banners.filter((announcement) => !isDismissed(announcement))
  const open = announcements.find((announcement) => announcement.id === openId)
  const dialog = (
    <AnnouncementDialog announcement={open} fields={fields} onClose={() => setOpenId(null)} />
  )

  return (
    <IdPrefixProvider value={fluentProviderId}>
      <FluentProvider theme={webLightTheme} className={styles.banner}>
        {visible.map((announcement) => (
          <MessageBar
            key={announcement.id}
            intent={getIntent(announcement)}
            icon={announcement.status === 'planned' ? <CalendarClock20Regular /> : undefined}
            layout='multiline'
            className={styles.message}
            role='button'
            tabIndex={0}
            aria-haspopup='dialog'
            aria-label={format(strings.Banner.OpenDetails, announcement.title)}
            onClick={() => setOpenId(announcement.id)}
            onKeyDown={(event) => {
              if (event.key === 'Enter' || event.key === ' ') {
                event.preventDefault()
                setOpenId(announcement.id)
              }
            }}>
            <MessageBarBody>
              <MessageBarTitle>
                {announcement.pinned && (
                  <Pin16Filled
                    className={styles.pin}
                    title={strings.Aria.PinnedTitle}
                    aria-label={strings.Aria.PinnedTitle}
                  />
                )}
                {announcement.title}
                <StatusBadge status={announcement.status} className={styles.status} />
              </MessageBarTitle>{' '}
              {preview(announcement.content)}
            </MessageBarBody>
            <MessageBarActions
              containerAction={
                <Button
                  appearance='transparent'
                  icon={<DismissRegular />}
                  title={strings.Banner.DismissTitle}
                  aria-label={strings.Banner.DismissTitle}
                  onClick={(event) => {
                    event.stopPropagation()
                    dismiss(announcement)
                  }}
                  onKeyDown={(event) => event.stopPropagation()}
                />
              }
            />
          </MessageBar>
        ))}
        {editor ? (
          // The plain dialog is shown while the editor functions are fetched
          <Suspense fallback={dialog}>
            <AnnouncementDialogs
              announcement={open}
              fields={fields}
              editor={editor}
              onClose={() => setOpenId(null)}
              onChanged={onChanged}
            />
          </Suspense>
        ) : (
          dialog
        )}
      </FluentProvider>
    </IdPrefixProvider>
  )
}

import type { IAnnouncement } from '../../Announcement/components/types'

/**
 * Whether the banner has something to show: an active announcement marked
 * "Vis som banner", or the announcement a deep link asks for
 *
 * @param announcements Active announcements the user may see
 * @param linkedId ID of the announcement of a deep link
 */
export function hasBannerContent(
  announcements: Pick<IAnnouncement, 'id' | 'showAsBanner'>[],
  linkedId?: string | null
): boolean {
  return announcements.some(
    (announcement) => announcement.showAsBanner || (!!linkedId && announcement.id === linkedId)
  )
}

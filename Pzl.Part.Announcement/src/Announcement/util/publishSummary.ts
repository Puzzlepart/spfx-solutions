import strings from 'AnnouncementStrings'
import {
  AUDIENCE_FIELD,
  END_DATE_FIELD,
  NOTIFY_TEAMS_FIELD,
  SEVERITY_FIELD,
  SHOW_AS_BANNER_FIELD,
  START_DATE_FIELD,
  STATUS_FIELD
} from '../constants'
import { isAlwaysNotified, Severity, toStatus } from '../model'
import { formatDateInputValue, parseDateInputValue } from './fieldValue'

/**
 * Who the notification service notifies about the list's announcements when an
 * announcement has no audience
 */
export interface INotificationRecipients {
  /**
   * Names of the groups in «Standard mottakergrupper» that were found
   */
  groups: string[]
  /**
   * Number of groups whose name could not be found
   */
  unknownGroups: number
}

export interface IPublishSummary {
  /**
   * Where the announcement is shown, and who is notified in Teams
   */
  text: string
  /**
   * Whether saving leads to a Teams notification
   */
  notifies: boolean
}

export interface IPublishSummaryInput {
  /**
   * Form values keyed by internal name, as shown (with «Varsle i Teams» locked)
   */
  values: Record<string, any>
  /**
   * Whether the form has «Vis som banner»
   */
  hasBannerField: boolean
  /**
   * Levels the notification service always notifies about
   */
  alwaysNotified: Severity[]
  /**
   * Recipients from the notification configuration. `null` when the list has no
   * active row with driftsmeldinger turned on, or it could not be read; the
   * summary then says nothing about Teams.
   */
  recipients: INotificationRecipients | null
  now?: Date
}

/**
 * Replaces `{0}`, `{1}` … in a string
 */
function format(text: string, ...args: Array<string | number>): string {
  return text.replace(/\{(\d+)\}/g, (match, index) => String(args[Number(index)] ?? match))
}

/**
 * Joins names as «A», «B» og «C»
 */
function joinNames(names: string[]): string {
  if (names.length <= 1) return names.join('')
  return `${names.slice(0, -1).join(', ')} ${strings.PublishSummary.And} ${names[names.length - 1]}`
}

/**
 * The groups that are notified: the audience chosen in the form, otherwise
 * the default groups of the configuration. Empty when no name is known.
 */
function recipientNames(
  values: Record<string, any>,
  recipients: INotificationRecipients
): string[] {
  const audience: Array<{ text?: string }> = Array.isArray(values[AUDIENCE_FIELD])
    ? values[AUDIENCE_FIELD]
    : []
  if (audience.length) {
    return audience
      .map((group) => group.text)
      .filter(Boolean)
      .map((name) => `«${name}»`)
  }
  const names = recipients.groups.map((name) => `«${name}»`)
  if (!names.length) return []
  const { unknownGroups } = recipients
  if (unknownGroups === 1) names.push(strings.PublishSummary.OneMoreGroup)
  if (unknownGroups > 1) names.push(format(strings.PublishSummary.MoreGroups, unknownGroups))
  return names
}

/**
 * What happens when a new announcement is saved: where it is shown, and
 * whether and to whom the notification service sends a Teams notification.
 * Follows the service (`classify` in Pzl.Ext.Notification): a notification is
 * sent when «Varsle i Teams» is set or the level is always notified, unless the
 * announcement is resolved, and only while it is active (start date passed,
 * end date not passed).
 */
export function getPublishSummary(input: IPublishSummaryInput): IPublishSummary {
  const { values, recipients, alwaysNotified } = input
  const now = input.now ?? new Date()
  const banner = input.hasBannerField && values[SHOW_AS_BANNER_FIELD] === true
  const shown = banner ? strings.PublishSummary.ShownWithBanner : strings.PublishSummary.Shown
  if (!recipients) return { text: shown, notifies: false }

  const start = parseDateInputValue(values[START_DATE_FIELD])
  const end = parseDateInputValue(values[END_DATE_FIELD])
  const ended = !!end && end < now
  const notifies =
    (values[NOTIFY_TEAMS_FIELD] === true ||
      isAlwaysNotified(values[SEVERITY_FIELD], alwaysNotified)) &&
    toStatus(values[STATUS_FIELD]) !== 'resolved' &&
    !ended
  if (!notifies) return { text: `${shown} ${strings.PublishSummary.NotNotified}`, notifies }

  const later = !!start && start > now
  const names = recipientNames(values, recipients)
  const when = later
    ? format(strings.PublishSummary.WhenStarts, formatDateInputValue(values[START_DATE_FIELD]))
    : strings.PublishSummary.WhenSaved
  const teams = names.length
    ? format(strings.PublishSummary.NotifiedGroups, joinNames(names), when)
    : format(strings.PublishSummary.Notified, when)
  return { text: `${shown} ${teams}`, notifies }
}

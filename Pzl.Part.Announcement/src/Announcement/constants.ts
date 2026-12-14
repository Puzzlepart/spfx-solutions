/**
 * Internal name of the content field, rendered as markdown without a label
 */
export const CONTENT_FIELD = 'PzlContent'

/**
 * Internal name of the "notified in Teams" field, shown under «Handlinger og varsling» in the details dialog, for users who may edit the list
 */
export const NOTIFIED_AT_FIELD = 'PzlNotifiedAt'

/**
 * Internal name of the "show as banner" field (v1.5.0), read by the
 * AnnouncementBanner application customizer
 */
export const SHOW_AS_BANNER_FIELD = 'PzlShowAsBanner'

/**
 * Internal name of the status field (v2.0.0)
 */
export const STATUS_FIELD = 'PzlStatus'

/**
 * Internal name of the start date field (start of the display period)
 */
export const START_DATE_FIELD = 'PzlStartDate'

/**
 * Internal name of SharePoint's audience targeting field, when the list has
 * audience targeting turned on
 */
export const AUDIENCE_FIELD = '_ModernAudienceTargetUserField'

/**
 * Internal name of the end date field (end of the display period)
 */
export const END_DATE_FIELD = 'PzlEndDate'

/**
 * Internal name of the message level field
 */
export const SEVERITY_FIELD = 'PzlSeverity'

/**
 * Internal names of the fields of the notification add-on (Pzl.Ext.Notification)
 */
export const NOTIFY_TEAMS_FIELD = 'PzlNotifyTeams'
export const NOTIFY_AGAIN_FIELD = 'PzlNotifyAgain'

/**
 * Fields added after v1.0.0 (pinning in v1.1.0, banner in v1.5.0, status in
 * v2.0.0) and the fields of the notification add-on. Lists provisioned with an
 * older template do not have them, so queries are retried without them on
 * failure.
 */
export const OPTIONAL_FIELDS = [
  'PzlPinned',
  SHOW_AS_BANNER_FIELD,
  STATUS_FIELD,
  NOTIFY_TEAMS_FIELD,
  NOTIFY_AGAIN_FIELD,
  NOTIFIED_AT_FIELD
]

/**
 * Default fields shown in the details dialog (matches the behaviour before the
 * fields became configurable). The property is still called `popoverFields`.
 */
export const DEFAULT_POPOVER_FIELDS: Record<string, boolean> = {
  PzlContent: true,
  PzlStartDate: true,
  PzlEndDate: true,
  PzlAffectedSystems: true,
  PzlConsequences: true,
  PzlResponsible: true
}

/**
 * Fields written by the notification service, or only meaningful on existing
 * items («Varsle på nytt», set from the details dialog). Never shown in the
 * create form, even if the list schema does not say `ShowInNewForm="FALSE"`.
 */
export const SERVICE_MANAGED_FIELDS = [NOTIFIED_AT_FIELD, NOTIFY_AGAIN_FIELD]

/**
 * Whether a field is shown in the create form, given the web part's
 * `formFields` setting (`false` = hidden, anything else = shown)
 *
 * @param internalName Internal name of the field
 * @param formFields The web part's `formFields` property
 */
export function isFormFieldEnabled(
  internalName: string,
  formFields: Record<string, boolean> | undefined
): boolean {
  return formFields?.[internalName] !== false
}

/**
 * Title of the configuration list of the notification add-on, and the fields
 * the web part reads from it
 */
export const NOTIFICATION_CONFIG_LIST = 'Varslingskonfigurasjon'

/**
 * Field types the create form knows how to edit. Other field types are left out
 * of the form (and get their default value from the list).
 */
export const SUPPORTED_FORM_FIELD_TYPES = [
  'Text',
  'Note',
  'Choice',
  'MultiChoice',
  'DateTime',
  'Boolean',
  'User',
  'UserMulti',
  'Number',
  'Currency',
  'URL'
]

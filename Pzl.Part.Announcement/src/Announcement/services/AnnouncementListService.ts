import { BaseComponentContext } from '@microsoft/sp-component-base'
import { spfi, SPFI, SPFx, PrincipalSource, PrincipalType } from '@pnp/sp'
import '@pnp/sp/webs'
import '@pnp/sp/lists'
import '@pnp/sp/items'
import '@pnp/sp/fields'
import '@pnp/sp/content-types'
import '@pnp/sp/security'
import '@pnp/sp/profiles'
import '@pnp/sp/site-users/web'
import { PermissionKind } from '@pnp/sp/security'
import { IFieldInfo } from '@pnp/sp/fields'
import strings from 'AnnouncementStrings'
import { IListField } from '../components/types'
import {
  NOTIFICATION_CONFIG_LIST,
  SERVICE_MANAGED_FIELDS,
  SUPPORTED_FORM_FIELD_TYPES
} from '../constants'
import { Severity, toKnownSeverity } from '../model'
import { groupClaimKeys, parseConfiguredGroups } from '../util/notificationGroups'
import type { INotificationRecipients } from '../util/publishSummary'
import { FALLBACK_FIELDS } from './fallbackFields'

/**
 * A person or group returned by the people picker search
 */
export interface IPersonOption {
  /**
   * Claims key (login name) used with `ensureUser`. For a person read from
   * an existing item it is only a unique key; `id` is used instead.
   */
  key: string
  /**
   * ID of the user on the site, when known (people already on an item)
   */
  id?: number
  text: string
  email?: string
  isGroup: boolean
}

/**
 * Fields from the base content type (Item) that are still useful to show in the details dialog
 */
const BASE_TYPE_FIELDS_TO_KEEP = ['Title', 'Author', 'Editor', 'Created', 'Modified']

/**
 * Reads an attribute from a field's `SchemaXml`
 */
function schemaAttribute(schemaXml: string, name: string): string | undefined {
  // Note: `\\s` because this is a template literal (`\s` would be a plain "s")
  const match = new RegExp(`\\s${name}="([^"]*)"`, 'i').exec(schemaXml ?? '')
  return match ? match[1] : undefined
}

/**
 * Settings that can override the field definition from the content type: the
 * list field (list-level schema) and the content type's field link
 * (hidden/required as set under list settings).
 */
export interface IFieldOverrides {
  /**
   * The list field (list-level schema and typed properties such as `RichText`)
   */
  listField?: IFieldInfo
  linkHidden?: boolean
  linkRequired?: boolean
}

/**
 * Maps `SP.Field` to `IListField`
 *
 * @param info Field from the content type
 * @param overrides List field schema and field link settings
 */
export function mapField(info: IFieldInfo, overrides: IFieldOverrides = {}): IListField {
  const choices: any = info.Choices
  // List field first: list-level settings are what the list forms use
  const schemas = [overrides.listField?.SchemaXml, info.SchemaXml].filter(Boolean)
  // Typed properties of the derived field types (SP.FieldMultiLineText.RichText,
  // SP.FieldDateTime.DisplayFormat, SP.FieldUser.SelectionMode), when present
  const typed = (name: string): any => {
    const fromList = (overrides.listField as any)?.[name]
    return fromList !== undefined ? fromList : (info as any)[name]
  }
  const attribute = (name: string) =>
    schemas.map((schema) => schemaAttribute(schema, name)).filter((value) => value !== undefined)
  const first = (name: string) => attribute(name)[0] ?? ''
  const anyTrue = (name: string) => attribute(name).some((value) => /^true$/i.test(value))
  const anyFalse = (name: string) => attribute(name).some((value) => /^false$/i.test(value))
  return {
    internalName: info.InternalName,
    entityPropertyName: info.EntityPropertyName || info.InternalName,
    title: info.Title,
    description: info.Description ?? '',
    type: info.TypeAsString,
    required: overrides.linkRequired ?? info.Required === true,
    readOnly: info.ReadOnlyField === true,
    hidden: info.Hidden === true || overrides.linkHidden === true || anyTrue('Hidden'),
    fromBaseType: info.FromBaseType === true,
    choices: Array.isArray(choices) ? choices : choices?.results,
    defaultValue: info.DefaultValue ?? undefined,
    richText: typed('RichText') === true || /^true$/i.test(first('RichText')),
    dateOnly:
      info.TypeAsString === 'DateTime' &&
      (typeof typed('DisplayFormat') === 'number'
        ? typed('DisplayFormat') === 0
        : !/^DateTime$/i.test(first('Format'))),
    allowGroups:
      typed('SelectionMode') === 1 || /^PeopleAndGroups$/i.test(first('UserSelectionMode')),
    showInNewForm: !anyFalse('ShowInNewForm')
  }
}

/**
 * Whether the field can be edited in the create form
 */
export function isFormField(field: IListField): boolean {
  return (
    !field.hidden &&
    !field.readOnly &&
    field.showInNewForm &&
    !SERVICE_MANAGED_FIELDS.includes(field.internalName) &&
    (!field.fromBaseType || field.internalName === 'Title') &&
    SUPPORTED_FORM_FIELD_TYPES.includes(field.type)
  )
}

/**
 * Site URL as compared between the web part and the notification
 * configuration: trimmed, lower case, no trailing slash
 */
function normalizeUrl(url: string | null | undefined): string {
  return (url ?? '').trim().replace(/\/+$/, '').toLowerCase()
}

/**
 * A row in the configuration list of the notification add-on
 * (`Pzl.Ext.Notification/Templates/NotificationConfig.xml`)
 */
export interface INotificationConfigRow {
  PzlSiteUrl?: string | null
  PzlNotifyAnnouncements?: boolean | null
  PzlNotifySeverities?: string[] | null
  PzlAnnouncementListTitle?: string | null
  PzlDefaultGroupIds?: string | null
}

/**
 * The rows of the notification configuration that apply to an announcement
 * list. Follows the notification service: the row must be for the list's site,
 * have driftsmeldinger turned on, and name this list if it names one.
 *
 * @param rows Active rows of the configuration list
 * @param siteUrl Site that hosts the announcement list
 * @param listTitle Title of the announcement list
 */
export function matchingConfigRows(
  rows: INotificationConfigRow[],
  siteUrl: string,
  listTitle: string
): INotificationConfigRow[] {
  return rows.filter(
    (row) =>
      normalizeUrl(row.PzlSiteUrl) === normalizeUrl(siteUrl) &&
      row.PzlNotifyAnnouncements === true &&
      (!row.PzlAnnouncementListTitle?.trim() || row.PzlAnnouncementListTitle.trim() === listTitle)
  )
}

/**
 * The levels that are always notified («Nivåer som alltid varsles») for an
 * announcement list, from the active rows of the notification configuration
 * (see `matchingConfigRows`).
 *
 * @param rows Active rows of the configuration list
 * @param siteUrl Site that hosts the announcement list
 * @param listTitle Title of the announcement list
 */
export function alwaysNotifiedSeverities(
  rows: INotificationConfigRow[],
  siteUrl: string,
  listTitle: string
): Severity[] {
  const severities = matchingConfigRows(rows, siteUrl, listTitle)
    .reduce<string[]>((values, row) => values.concat(row.PzlNotifySeverities ?? []), [])
    .map(toKnownSeverity)
    .filter((severity) => severity !== null)
  return severities.filter((severity, index) => severities.indexOf(severity) === index)
}

/**
 * Service for the announcement list: schema, permissions, people search,
 * create and update, and the notification configuration.
 */
export class AnnouncementListService {
  private _sp: SPFI
  private _fields: Promise<IListField[]>
  private _siteUrl: string
  private _siteOrigin: string
  private _alwaysNotified: Promise<Severity[]>
  private _notificationConfig: Promise<INotificationConfigRow[] | null>
  private _recipients: Promise<INotificationRecipients | null>

  /**
   * @param context Component context (web part or application customizer)
   * @param _listTitle Title of the announcement list
   * @param siteUrl Site that hosts the list. Defaults to the current web.
   * @param _notificationConfigSiteUrl Site that hosts the configuration list of
   * the notification add-on. Defaults to the list's site, then the root site.
   */
  constructor(
    private _context: BaseComponentContext,
    private _listTitle: string = strings.AnnouncementsListName,
    siteUrl?: string,
    private _notificationConfigSiteUrl?: string
  ) {
    this._sp = (siteUrl ? spfi(siteUrl) : spfi()).using(SPFx(_context))
    this._siteUrl = siteUrl || _context.pageContext.web.absoluteUrl
    this._siteOrigin = new URL(this._siteUrl).origin
  }

  public get sp(): SPFI {
    return this._sp
  }

  /**
   * The announcement list
   */
  public get list() {
    return this._sp.web.lists.getByTitle(this._listTitle)
  }

  /**
   * Fields of the list's default content type (hidden fields and most base type
   * fields left out), in content type order. Memoized. Falls back to the fields
   * of the template if the schema cannot be read.
   */
  public getFields(): Promise<IListField[]> {
    if (!this._fields) {
      this._fields = this._loadFields().catch(() => FALLBACK_FIELDS)
    }
    return this._fields
  }

  private async _loadFields(): Promise<IListField[]> {
    const contentTypes = await this.list.contentTypes.select('StringId', 'Name', 'Hidden')()
    const defaultContentType =
      contentTypes.find(
        (ct) =>
          ct.StringId.indexOf('0x01') === 0 && ct.StringId.indexOf('0x0120') !== 0 && !ct.Hidden
      ) ?? contentTypes[0]
    let fields: IListField[]
    if (defaultContentType) {
      const contentType = this.list.contentTypes.getById(defaultContentType.StringId)
      const [infos, links, listFields] = await Promise.all([
        contentType.fields(),
        contentType.fieldLinks(),
        this.list.fields()
      ])
      const listFieldById = new Map(listFields.map((field) => [field.Id, field]))
      const linkById = new Map(links.map((link) => [link.Id, link]))
      fields = infos.map((info) =>
        mapField(info, {
          listField: listFieldById.get(info.Id),
          linkHidden: linkById.get(info.Id)?.Hidden,
          linkRequired: linkById.get(info.Id)?.Required
        })
      )
    } else {
      fields = (await this.list.fields()).map((info) => mapField(info))
    }
    return fields.filter(
      (field) =>
        !field.hidden &&
        (!field.fromBaseType || BASE_TYPE_FIELDS_TO_KEEP.includes(field.internalName))
    )
  }

  /**
   * The levels the notification add-on always notifies about for this list
   * («Nivåer som alltid varsles» in *Varslingskonfigurasjon*). Used to show
   * «Varsle i Teams» as selected. Memoized. Empty when the add-on is not
   * installed, the list has no row, or the user may not read the configuration.
   */
  public getAlwaysNotifiedSeverities(): Promise<Severity[]> {
    if (!this._alwaysNotified) {
      this._alwaysNotified = this._getNotificationConfig()
        .then((rows) => alwaysNotifiedSeverities(rows ?? [], this._siteUrl, this._listTitle))
        .catch((): Severity[] => [])
    }
    return this._alwaysNotified
  }

  /**
   * Who the notification add-on notifies about announcements without an
   * audience: the names of the groups in «Standard mottakergrupper», looked up
   * with SharePoint's people picker (no Graph permissions needed). A group that
   * cannot be looked up gets the name written next to its ID in the field, if
   * any. Memoized. `null` when the list has no matching row, or the user may
   * not read the configuration.
   */
  public getNotificationRecipients(): Promise<INotificationRecipients | null> {
    if (!this._recipients) {
      this._recipients = this._loadNotificationRecipients().catch(() => null)
    }
    return this._recipients
  }

  private async _loadNotificationRecipients(): Promise<INotificationRecipients | null> {
    const rows = matchingConfigRows(
      (await this._getNotificationConfig()) ?? [],
      this._siteUrl,
      this._listTitle
    )
    if (!rows.length) return null
    const groups = parseConfiguredGroups(rows.map((row) => row.PzlDefaultGroupIds))
    const names = await Promise.all(
      groups.map(async (group) => (await this._lookUpGroupName(group.id)) ?? group.writtenName)
    )
    return {
      groups: names.filter((name): name is string => !!name),
      unknownGroups: names.filter((name) => !name).length
    }
  }

  /**
   * The display name of an Entra group, resolved by its claims key with
   * SharePoint's people picker. `null` when it cannot be resolved.
   *
   * @param id Entra object ID of the group
   */
  private async _lookUpGroupName(id: string): Promise<string | null> {
    for (const key of groupClaimKeys(id)) {
      try {
        const entity = await this._sp.profiles.clientPeoplePickerResolveUser({
          QueryString: key,
          MaximumEntitySuggestions: 1,
          AllowEmailAddresses: false,
          PrincipalType: PrincipalType.All,
          PrincipalSource: PrincipalSource.All
        })
        const objectId = entity?.EntityData?.ObjectId?.toLowerCase()
        if (entity?.IsResolved && entity.DisplayText && (!objectId || objectId === id)) {
          return entity.DisplayText
        }
      } catch {
        // Not this kind of group, or the lookup failed: try the next key
      }
    }
    return null
  }

  /**
   * The active rows of the notification configuration, from the first site
   * where the list can be read. Memoized. `null` when there is none.
   */
  private _getNotificationConfig(): Promise<INotificationConfigRow[] | null> {
    if (!this._notificationConfig) {
      this._notificationConfig = this._loadNotificationConfig().catch(() => null)
    }
    return this._notificationConfig
  }

  private async _loadNotificationConfig(): Promise<INotificationConfigRow[] | null> {
    const candidates = this._notificationConfigSiteUrl
      ? [this._notificationConfigSiteUrl]
      : [this._siteUrl, this._siteOrigin]
    const sites = candidates.filter(
      (url, index) => candidates.findIndex((u) => normalizeUrl(u) === normalizeUrl(url)) === index
    )
    for (const site of sites) {
      try {
        const rows: INotificationConfigRow[] = await spfi(site)
          .using(SPFx(this._context))
          .web.lists.getByTitle(NOTIFICATION_CONFIG_LIST)
          .items.select(
            'PzlSiteUrl',
            'PzlNotifyAnnouncements',
            'PzlNotifySeverities',
            'PzlAnnouncementListTitle',
            'PzlDefaultGroupIds'
          )
          .filter('PzlActive eq 1')()
        return rows
      } catch {
        // No configuration list on this site (or no access), try the next one
      }
    }
    return null
  }

  /**
   * Whether the current user may add items to the list
   */
  public canCreateItems(): Promise<boolean> {
    return this.list.currentUserHasPermissions(PermissionKind.AddListItems).catch(() => false)
  }

  /**
   * Whether the current user may edit items in the list (quick actions)
   */
  public canEditItems(): Promise<boolean> {
    return this.list.currentUserHasPermissions(PermissionKind.EditListItems).catch(() => false)
  }

  /**
   * Updates fields on an item
   *
   * @param id Item ID
   * @param values Field values keyed by entity property name
   */
  public async updateItem(id: string, values: Record<string, any>): Promise<void> {
    await this.list.items.getById(Number(id)).update(values)
  }

  /**
   * Adds an item to the list
   *
   * @param values Field values keyed by internal name (user fields as `<Name>Id`)
   */
  public async addItem(values: Record<string, any>): Promise<void> {
    await this.list.items.add(values)
  }

  /**
   * Searches for people (and optionally groups) using the people picker API
   *
   * @param query Search text
   * @param allowGroups Include security groups and SharePoint groups
   */
  public async searchPeople(query: string, allowGroups: boolean): Promise<IPersonOption[]> {
    if (!query || query.trim().length < 2) return []
    const results = await this._sp.profiles.clientPeoplePickerSearchUser({
      QueryString: query.trim(),
      MaximumEntitySuggestions: 10,
      AllowEmailAddresses: true,
      PrincipalType: allowGroups ? PrincipalType.All : PrincipalType.User,
      PrincipalSource: PrincipalSource.All
    })
    return results.map((result) => ({
      key: result.Key,
      text: result.DisplayText,
      email: result.EntityData?.Email,
      isGroup: result.EntityType !== 'User'
    }))
  }

  /**
   * Ensures the user/group exists on the site and returns its ID
   *
   * @param key Claims key (login name)
   */
  public async ensureUserId(key: string): Promise<number> {
    const user = await this._sp.web.ensureUser(key)
    return user.Id
  }
}

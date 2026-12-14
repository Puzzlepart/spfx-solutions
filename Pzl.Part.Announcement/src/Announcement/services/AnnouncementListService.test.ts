import type { BaseComponentContext } from '@microsoft/sp-component-base'
import { AnnouncementListService, INotificationConfigRow } from './AnnouncementListService'

const SITE = 'https://contoso.sharepoint.com'
const A = '375d530d-1776-480d-b2b1-f2cec2f38862'
const B = '0f3c1a2b-4d5e-4f60-8a9b-0c1d2e3f4a5b'
const C = '9a8b7c6d-5e4f-4a3b-8c2d-1e0f9a8b7c6d'

interface IEntity {
  IsResolved: boolean
  DisplayText: string
  EntityData?: { ObjectId?: string }
}

/**
 * A service for the Driftsmeldinger list on `SITE`, with the configuration rows
 * and people picker answers given (keyed by claims key; other keys throw)
 */
function createService(rows: INotificationConfigRow[] | null, entities: Record<string, IEntity>) {
  const service = new AnnouncementListService({} as BaseComponentContext, 'Driftsmeldinger', SITE)
  const resolve = jest.fn(({ QueryString }: { QueryString: string }) =>
    entities[QueryString]
      ? Promise.resolve(entities[QueryString])
      : Promise.reject(new Error('404'))
  )
  Object.assign(service, {
    _sp: { profiles: { clientPeoplePickerResolveUser: resolve } },
    _getNotificationConfig: () => Promise.resolve(rows)
  })
  return { service, resolve }
}

const row = (
  groups: string,
  extra: Partial<INotificationConfigRow> = {}
): INotificationConfigRow => ({
  PzlSiteUrl: `${SITE}/`,
  PzlNotifyAnnouncements: true,
  PzlDefaultGroupIds: groups,
  ...extra
})

describe('AnnouncementListService.getNotificationRecipients', () => {
  it('looks up the names of the default groups with the people picker', async () => {
    const { service, resolve } = createService([row(`${A}\n${B}`)], {
      [`c:0t.c|tenant|${A}`]: {
        IsResolved: true,
        DisplayText: 'Alle ansatte',
        EntityData: { ObjectId: A }
      },
      [`c:0t.c|tenant|${B}`]: { IsResolved: false, DisplayText: `c:0t.c|tenant|${B}` },
      [`c:0o.c|federateddirectoryclaimprovider|${B}`]: {
        IsResolved: true,
        DisplayText: 'Svaneposten'
      }
    })
    await expect(service.getNotificationRecipients()).resolves.toEqual({
      groups: ['Alle ansatte', 'Svaneposten'],
      unknownGroups: 0
    })
    expect(resolve).toHaveBeenCalledWith(
      expect.objectContaining({ QueryString: `c:0t.c|tenant|${A}` })
    )
  })

  it('falls back to the name written next to the ID, and counts groups without a name', async () => {
    const { service } = createService([row(`${A} Pilot Svaneposten\n${B}`), row(C)], {
      // Another object than the one asked for is not used
      [`c:0t.c|tenant|${A}`]: {
        IsResolved: true,
        DisplayText: 'Feil gruppe',
        EntityData: { ObjectId: C }
      }
    })
    await expect(service.getNotificationRecipients()).resolves.toEqual({
      groups: ['Pilot Svaneposten'],
      unknownGroups: 2
    })
  })

  it('is null when no active row applies to the list, or the configuration cannot be read', async () => {
    const otherSite = row(A, { PzlSiteUrl: `${SITE}/sites/lederportal` })
    const otherList = row(A, { PzlAnnouncementListTitle: 'Andre meldinger' })
    const turnedOff = row(A, { PzlNotifyAnnouncements: false })
    await expect(
      createService([otherSite, otherList, turnedOff], {}).service.getNotificationRecipients()
    ).resolves.toBeNull()
    await expect(createService(null, {}).service.getNotificationRecipients()).resolves.toBeNull()
  })
})

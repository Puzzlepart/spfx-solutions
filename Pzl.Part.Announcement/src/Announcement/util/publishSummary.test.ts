import { getPublishSummary, IPublishSummaryInput } from './publishSummary'

const now = new Date(2026, 11, 14, 10, 0)

function summary(input: Partial<IPublishSummaryInput>) {
  return getPublishSummary({
    values: {},
    hasBannerField: true,
    alwaysNotified: ['critical'],
    recipients: { groups: ['Pilot Svaneposten'], unknownGroups: 0 },
    now,
    ...input
  })
}

describe('getPublishSummary', () => {
  it('only says where the announcement is shown when the list has no notification configuration', () => {
    expect(summary({ recipients: null, values: { PzlNotifyTeams: true } })).toEqual({
      text: 'Meldingen vises i driftsmeldingene på intranettet.',
      notifies: false
    })
  })

  it('mentions the banner when «Vis som banner» is on', () => {
    expect(summary({ recipients: null, values: { PzlShowAsBanner: true } }).text).toBe(
      'Meldingen vises i driftsmeldingene og som banner øverst på intranettet.'
    )
    expect(
      summary({ recipients: null, hasBannerField: false, values: { PzlShowAsBanner: true } }).text
    ).toBe('Meldingen vises i driftsmeldingene på intranettet.')
  })

  it('says that the announcement is not notified', () => {
    expect(summary({ values: { PzlSeverity: 'Informasjon', PzlNotifyTeams: false } })).toEqual({
      text: 'Meldingen vises i driftsmeldingene på intranettet. Den varsles ikke i Teams.',
      notifies: false
    })
  })

  it('names the recipient groups when «Varsle i Teams» is on', () => {
    expect(summary({ values: { PzlSeverity: 'Informasjon', PzlNotifyTeams: true } })).toEqual({
      text:
        'Meldingen vises i driftsmeldingene på intranettet. ' +
        'Medlemmene av «Pilot Svaneposten» får varsel i Teams rett etter at du lagrer.',
      notifies: true
    })
  })

  it('notifies about the levels that are always notified', () => {
    const result = summary({ values: { PzlSeverity: 'Kritisk', PzlShowAsBanner: true } })
    expect(result.notifies).toBe(true)
    expect(result.text).toBe(
      'Meldingen vises i driftsmeldingene og som banner øverst på intranettet. ' +
        'Medlemmene av «Pilot Svaneposten» får varsel i Teams rett etter at du lagrer.'
    )
  })

  it('does not notify about a resolved announcement, or one whose end date has passed', () => {
    expect(summary({ values: { PzlNotifyTeams: true, PzlStatus: 'Løst' } }).notifies).toBe(false)
    expect(
      summary({ values: { PzlNotifyTeams: true, PzlEndDate: '2026-12-13T12:00' } }).notifies
    ).toBe(false)
  })

  it('says when the notification is sent for an announcement that starts later', () => {
    expect(
      summary({ values: { PzlNotifyTeams: true, PzlStartDate: '2026-12-15T08:00' } }).text
    ).toBe(
      'Meldingen vises i driftsmeldingene på intranettet. ' +
        'Medlemmene av «Pilot Svaneposten» får varsel i Teams når meldingen starter 15.12.2026 kl. 08:00.'
    )
    expect(
      summary({ values: { PzlNotifyTeams: true, PzlStartDate: '2026-12-14T09:00' } }).text
    ).toContain('rett etter at du lagrer')
  })

  it('names the audience instead of the default groups', () => {
    const values = {
      PzlNotifyTeams: true,
      _ModernAudienceTargetUserField: [{ key: 'a', text: 'Ledere' }]
    }
    expect(summary({ values }).text).toContain('Medlemmene av «Ledere» får varsel')
  })

  it('lists several groups and counts the ones without a name', () => {
    const values = { PzlNotifyTeams: true }
    expect(
      summary({ values, recipients: { groups: ['A', 'B', 'C'], unknownGroups: 0 } }).text
    ).toContain('Medlemmene av «A», «B» og «C» får varsel')
    expect(summary({ values, recipients: { groups: ['A'], unknownGroups: 1 } }).text).toContain(
      'Medlemmene av «A» og én gruppe til får varsel'
    )
    expect(summary({ values, recipients: { groups: ['A'], unknownGroups: 2 } }).text).toContain(
      'Medlemmene av «A» og 2 grupper til får varsel'
    )
    expect(summary({ values, recipients: { groups: [], unknownGroups: 1 } }).text).toBe(
      'Meldingen vises i driftsmeldingene på intranettet. Den varsles i Teams rett etter at du lagrer.'
    )
  })
})

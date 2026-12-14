import React from 'react'
import { createRoot, Root } from 'react-dom/client'
import * as testUtils from 'react-dom/test-utils'
import { IAnnouncement, IListField } from '../types'
import { FALLBACK_FIELDS } from '../../services/fallbackFields'
import { AnnouncementListService } from '../../services/AnnouncementListService'
import { Severity } from '../../model'
import { CreateAnnouncementDialog } from './CreateAnnouncementDialog'

const act: (callback: () => unknown) => Promise<void> = (React as any).act ?? testUtils.act

const fields: IListField[] = [
  ...FALLBACK_FIELDS,
  {
    ...FALLBACK_FIELDS[FALLBACK_FIELDS.length - 1],
    internalName: 'PzlNotifyTeams',
    entityPropertyName: 'PzlNotifyTeams',
    title: 'Varsle i Teams'
  }
]

const service = {
  getNotificationRecipients: jest.fn(() =>
    Promise.resolve({ groups: ['Pilot Svaneposten'], unknownGroups: 0 })
  ),
  searchPeople: jest.fn(() => Promise.resolve([]))
} as unknown as AnnouncementListService

/** The text of the summary above the buttons, or `null` */
const summaryText = (): string | null =>
  Array.from(document.querySelectorAll('[role="dialog"] .fui-MessageBar'))
    .map((bar) => bar.textContent ?? '')
    .find((text) => text.startsWith('Meldingen vises')) ?? null

const saveButtonText = (): string | undefined =>
  document.querySelector('[role="dialog"] button[type="submit"]')?.textContent ?? undefined

describe('CreateAnnouncementDialog', () => {
  let container: HTMLElement
  let root: Root

  beforeAll(() => {
    ;(globalThis as any).IS_REACT_ACT_ENVIRONMENT = true
    // jsdom has no ResizeObserver; Fluent's message bar uses it to wrap its actions
    ;(globalThis as any).ResizeObserver ??= class {
      public observe(): void {}
      public unobserve(): void {}
      public disconnect(): void {}
    }
  })

  beforeEach(() => {
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(async () => {
    await act(() => root.unmount())
    document.body.innerHTML = ''
  })

  const render = (alwaysNotified: Severity[], announcement?: IAnnouncement) =>
    act(async () => {
      root.render(
        <CreateAnnouncementDialog
          open
          fields={fields}
          alwaysNotified={alwaysNotified}
          service={service}
          announcement={announcement}
          onOpenChange={() => undefined}
          onSaved={() => undefined}
        />
      )
      await service.getNotificationRecipients()
    })

  it('says that a new announcement is not notified, and keeps the save button', async () => {
    await render([])
    expect(summaryText()).toBe(
      'Meldingen vises i driftsmeldingene på intranettet. Den varsles ikke i Teams.'
    )
    expect(saveButtonText()).toBe('Lagre')
  })

  it('names the recipient groups and says «Lagre og varsle» when the level is always notified', async () => {
    await render(['warning'])
    expect(summaryText()).toBe(
      'Meldingen vises i driftsmeldingene på intranettet. ' +
        'Medlemmene av «Pilot Svaneposten» får varsel i Teams rett etter at du lagrer.'
    )
    expect(saveButtonText()).toBe('Lagre og varsle')
  })

  it('shows no summary when an announcement is edited', async () => {
    await render(['warning'], { id: '1', title: 'Feil', values: {} } as IAnnouncement)
    expect(summaryText()).toBeNull()
    expect(saveButtonText()).toBe('Lagre')
  })
})

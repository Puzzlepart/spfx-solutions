import React from 'react'
import { createRoot, Root } from 'react-dom/client'
import * as testUtils from 'react-dom/test-utils'
import { IAnnouncement } from '../../../Announcement/components/types'
import { claimDeepLink, pageLoadRequest } from '../../../Announcement/util/deepLinkClaim'
import { AnnouncementBanner } from './AnnouncementBanner'

const act: (callback: () => unknown) => Promise<void> = (React as any).act ?? testUtils.act

function announcement(id: string, title: string, showAsBanner: boolean): IAnnouncement {
  return {
    id,
    title,
    severity: 'critical',
    status: 'ongoing',
    period: 'active',
    content: '<p>Innhold</p>',
    hasAccess: true,
    pinned: false,
    showAsBanner,
    notifiedAt: null,
    values: { Modified: '2026-12-01T10:00:00Z' }
  } as IAnnouncement
}

const bannerAnnouncement = announcement('1', 'Banner om nettverk', true)
const linkedAnnouncement = announcement('2', 'Feil i e-post', false)

/** The title of the open details dialog, or `null` */
const dialogTitle = (): string | null =>
  document.querySelector('[role="dialog"] h2')?.textContent ?? null

/** Titles of the message bars */
const barTitles = (container: HTMLElement): string[] =>
  Array.from(container.querySelectorAll('[role="button"][aria-haspopup="dialog"]')).map(
    (bar) => bar.getAttribute('aria-label') ?? ''
  )

describe('AnnouncementBanner', () => {
  let container: HTMLElement
  let root: Root

  beforeAll(() => {
    ;(globalThis as any).IS_REACT_ACT_ENVIRONMENT = true
  })

  beforeEach(() => {
    delete (window as any).__pzlAnnouncementDeepLinks
    window.localStorage.clear()
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(async () => {
    await act(() => root.unmount())
    document.body.innerHTML = ''
  })

  it('shows the announcements marked as banner, and no dialog without a link', async () => {
    await act(() =>
      root.render(
        <AnnouncementBanner announcements={[bannerAnnouncement, linkedAnnouncement]} fields={[]} />
      )
    )
    expect(barTitles(container)).toHaveLength(1)
    expect(barTitles(container)[0]).toContain('Banner om nettverk')
    expect(dialogTitle()).toBeNull()
  })

  it('opens the announcement of a deep link, also when it is not marked as banner', async () => {
    const link = { id: '2', request: pageLoadRequest('2') }
    await act(() =>
      root.render(
        <AnnouncementBanner
          announcements={[bannerAnnouncement, linkedAnnouncement]}
          fields={[]}
          link={link}
        />
      )
    )
    expect(dialogTitle()).toContain('Feil i e-post')
    expect(barTitles(container)).toHaveLength(1)
  })

  it('leaves the announcement to the web part when it has opened it', async () => {
    expect(claimDeepLink(pageLoadRequest('2'))).toBe(true)
    await act(() =>
      root.render(
        <AnnouncementBanner
          announcements={[bannerAnnouncement, linkedAnnouncement]}
          fields={[]}
          link={{ id: '2', request: pageLoadRequest('2') }}
        />
      )
    )
    expect(dialogTitle()).toBeNull()
  })

  it('shows the dialog only when the page has no top placeholder', async () => {
    await act(() =>
      root.render(
        <AnnouncementBanner
          announcements={[bannerAnnouncement, linkedAnnouncement]}
          fields={[]}
          link={{ id: '2', request: pageLoadRequest('2') }}
          dialogOnly
        />
      )
    )
    expect(barTitles(container)).toHaveLength(0)
    expect(dialogTitle()).toContain('Feil i e-post')
  })

  it('reads the list again for a Teams load message, and opens a new announcement', async () => {
    const newAnnouncement = announcement('3', 'Ny melding', false)
    const reload = jest.fn(() => Promise.resolve([bannerAnnouncement, newAnnouncement]))
    await act(() =>
      root.render(
        <AnnouncementBanner announcements={[bannerAnnouncement]} fields={[]} reload={reload} />
      )
    )
    expect(dialogTitle()).toBeNull()

    const message = {}
    await act(async () => {
      root.render(
        <AnnouncementBanner
          announcements={[bannerAnnouncement]}
          fields={[]}
          reload={reload}
          link={{ id: '3', request: message, reload: true }}
        />
      )
      // Let the list be read
      await reload.mock.results[0]?.value
    })
    expect(reload).toHaveBeenCalledTimes(1)
    expect(dialogTitle()).toContain('Ny melding')
    // The web part received the same message, and leaves it to the banner
    expect(claimDeepLink(message)).toBe(false)
  })
})

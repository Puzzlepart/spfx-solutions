import { claimDeepLink, pageLoadRequest } from './deepLinkClaim'

describe('claimDeepLink', () => {
  beforeEach(() => {
    delete (window as any).__pzlAnnouncementDeepLinks
  })

  it('gives a page load request to the first caller only', () => {
    expect(claimDeepLink(pageLoadRequest('12'))).toBe(true)
    expect(claimDeepLink(pageLoadRequest('12'))).toBe(false)
  })

  it('keeps the requests for different announcements apart', () => {
    expect(claimDeepLink(pageLoadRequest('12'))).toBe(true)
    expect(claimDeepLink(pageLoadRequest('13'))).toBe(true)
  })

  it('gives each Teams load message to the first caller only', () => {
    const first = { type: 'message' }
    const second = { type: 'message' }
    expect(claimDeepLink(first)).toBe(true)
    expect(claimDeepLink(first)).toBe(false)
    // The same notification clicked again is a new message, and opens again
    expect(claimDeepLink(second)).toBe(true)
  })

  it('shares the claims between bundles through window', () => {
    expect(claimDeepLink(pageLoadRequest('7'))).toBe(true)
    expect((window as any).__pzlAnnouncementDeepLinks.keys['load:7']).toBe(true)
  })

  it('refuses an empty request', () => {
    expect(claimDeepLink(null)).toBe(false)
    expect(claimDeepLink(undefined)).toBe(false)
  })
})

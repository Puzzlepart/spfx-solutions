import { getTeamsLoadRedirectUrl, isTeamsLoadMessage, redirectOnTeamsLoad } from './teamsLoad'

const SITE = 'https://contoso.sharepoint.com'

/**
 * A Teams `load` message for a tab that opens the home page with a deep link
 *
 * @param deepLink `subEntityId` of the notification
 * @param site Origin of the intranet
 */
function load(deepLink: string, site: string = SITE): unknown {
  const dest = `${site}/?app=portals&driftsmelding=${encodeURIComponent(deepLink)}`
  const contentUrl = `${site}/_layouts/15/teamslogon.aspx?spfx=true&dest=${encodeURIComponent(dest)}`
  return { func: 'load', args: [{ entityId: 'intranet', contentUrl }] }
}

const home = { origin: SITE, pathname: '/' }

describe('isTeamsLoadMessage', () => {
  it('accepts a load message with a tab address', () => {
    expect(isTeamsLoadMessage(load('driftsmelding:12'))).toBe(true)
  })

  it('ignores other messages', () => {
    expect(isTeamsLoadMessage({ func: 'load', args: [{}] })).toBe(false)
    expect(isTeamsLoadMessage({ func: 'beforeUnload' })).toBe(false)
    expect(isTeamsLoadMessage('load')).toBe(false)
    expect(isTeamsLoadMessage(null)).toBe(false)
  })
})

describe('getTeamsLoadRedirectUrl', () => {
  it('sends the user to the news page of the notification', () => {
    expect(getTeamsLoadRedirectUrl(load('page:/sites/Leder/SitePages/Nyhet.aspx'), home)).toBe(
      '/sites/Leder/SitePages/Nyhet.aspx?app=portals'
    )
  })

  it('leaves an announcement on the home page to the web part and the banner', () => {
    expect(getTeamsLoadRedirectUrl(load('driftsmelding:12'), home)).toBeNull()
  })

  it('sends the user back to the home page for an announcement', () => {
    const newsPage = { origin: SITE, pathname: '/sites/Leder/SitePages/Nyhet.aspx' }
    expect(getTeamsLoadRedirectUrl(load('driftsmelding:12'), newsPage)).toBe(
      '/?app=portals&driftsmelding=driftsmelding%3A12'
    )
  })
})

describe('redirectOnTeamsLoad', () => {
  const send = (data: unknown, origin = 'https://teams.cloud.microsoft'): void => {
    window.dispatchEvent(new MessageEvent('message', { data, origin }))
  }

  it('hands each load message from Teams to the navigator', () => {
    // The test page is the home page of the intranet
    const site = window.location.origin
    const open = jest.fn()
    const stop = redirectOnTeamsLoad(open)
    send(load('page:/sites/Leder/SitePages/Nyhet.aspx', site))
    // An announcement on the current page: nothing to open, but a new notification
    send(load('driftsmelding:12', site))
    stop()
    expect(open).toHaveBeenCalledTimes(2)
    expect(open.mock.calls[0][0]).toBe('/sites/Leder/SitePages/Nyhet.aspx?app=portals')
    expect(open.mock.calls[1][0]).toBeNull()
  })

  it('ignores other messages and other origins', () => {
    const open = jest.fn()
    const stop = redirectOnTeamsLoad(open)
    send({ func: 'beforeUnload' })
    send(load('driftsmelding:12'), 'https://example.org')
    stop()
    expect(open).not.toHaveBeenCalled()
  })
})

import { checkPageAccess, getAccessCheckUrl, getPagePath } from './pageAccess'

const NEWS = '/sites/Lederportal/SitePages/KOSTRA-2027.aspx?app=portals'

/** A `fetch` that answers with the given status and body */
function answer(status: number, body?: unknown): jest.Mock {
  return jest.fn(() =>
    Promise.resolve({
      status,
      ok: status >= 200 && status < 300,
      json: () => Promise.resolve(body)
    } as Response)
  )
}

describe('getPagePath', () => {
  it('drops the query and decodes the path', () => {
    expect(getPagePath(NEWS)).toBe('/sites/Lederportal/SitePages/KOSTRA-2027.aspx')
    expect(getPagePath('/sites/x/SitePages/%C3%86rlig%20talt.aspx')).toBe(
      '/sites/x/SitePages/Ærlig talt.aspx'
    )
    expect(getPagePath('/sites/x/SitePages/Ærlig talt.aspx?app=portals')).toBe(
      '/sites/x/SitePages/Ærlig talt.aspx'
    )
  })
})

describe('getAccessCheckUrl', () => {
  it('asks the site the page belongs to', () => {
    const q = String.fromCharCode(39)
    expect(getAccessCheckUrl('/sites/Lederportal/SitePages/KOSTRA-2027.aspx')).toBe(
      `/sites/Lederportal/_api/web/GetFileByServerRelativePath(decodedurl=@p)?@p=${q}%2Fsites%2FLederportal%2FSitePages%2FKOSTRA-2027.aspx${q}&$select=Exists`
    )
  })

  it('handles the root site, subsites and folders in the library', () => {
    expect(getAccessCheckUrl('/SitePages/Hjem.aspx')).toMatch(/^\/_api\/web\//)
    expect(getAccessCheckUrl('/sites/x/sub/sitepages/Nyheter/a.aspx')).toMatch(
      /^\/sites\/x\/sub\/_api\/web\//
    )
  })

  it('doubles single quotes in the path', () => {
    const q = String.fromCharCode(39)
    expect(getAccessCheckUrl(`/sites/x/SitePages/Kari${q}s.aspx`)).toContain(
      encodeURIComponent(`${q}/sites/x/SitePages/Kari${q}${q}s.aspx${q}`)
    )
  })

  it('does not check pages outside a SitePages library', () => {
    expect(getAccessCheckUrl('/sites/x/Delte dokumenter/a.aspx')).toBeNull()
  })
})

describe('checkPageAccess', () => {
  it('allows a page that exists', async () => {
    const fetchFn = answer(200, { Exists: true })
    await expect(checkPageAccess(NEWS, fetchFn)).resolves.toBe('allowed')
    const [url, init] = fetchFn.mock.calls[0]
    expect(url).toMatch(/^\/sites\/Lederportal\/_api\/web\//)
    expect(init.credentials).toBe('same-origin')
  })

  it('reports a page SharePoint refuses', async () => {
    await expect(checkPageAccess(NEWS, answer(403))).resolves.toBe('denied')
    await expect(checkPageAccess(NEWS, answer(401))).resolves.toBe('denied')
  })

  it('reports a page that does not exist', async () => {
    await expect(checkPageAccess(NEWS, answer(404))).resolves.toBe('missing')
    await expect(checkPageAccess(NEWS, answer(200, { Exists: false }))).resolves.toBe('missing')
  })

  it('does not know on other answers, network errors and timeouts', async () => {
    await expect(checkPageAccess(NEWS, answer(500))).resolves.toBe('unknown')
    await expect(checkPageAccess(NEWS, answer(200, {}))).resolves.toBe('unknown')
    const failing = jest.fn(() => Promise.reject(new Error('offline')))
    await expect(checkPageAccess(NEWS, failing)).resolves.toBe('unknown')
    const hanging = jest.fn(() => new Promise<Response>(() => undefined))
    await expect(checkPageAccess(NEWS, hanging, 10)).resolves.toBe('unknown')
  })

  it('does not ask SharePoint about pages it does not check', async () => {
    const fetchFn = answer(200, { Exists: true })
    await expect(checkPageAccess('/sites/x/Dokumenter/a.aspx', fetchFn)).resolves.toBe('unknown')
    expect(fetchFn).not.toHaveBeenCalled()
  })
})

import { createDeepLinkNavigator, IDeepLinkNavigatorDependencies } from './deepLinkNavigator'
import { PageAccess } from './pageAccess'

const NEWS = '/sites/Lederportal/SitePages/KOSTRA-2027.aspx?app=portals'
const OTHER = '/SitePages/Lunsj.aspx?app=portals'

function dependencies(
  check: (url: string) => Promise<PageAccess>
): jest.Mocked<IDeepLinkNavigatorDependencies> {
  return { check: jest.fn(check), go: jest.fn(), notify: jest.fn(), clear: jest.fn() }
}

describe('createDeepLinkNavigator', () => {
  it('opens a page the user may read', async () => {
    const deps = dependencies(() => Promise.resolve('allowed'))
    await createDeepLinkNavigator(deps)(NEWS)
    expect(deps.go).toHaveBeenCalledWith(NEWS)
    expect(deps.notify).not.toHaveBeenCalled()
  })

  it('stays on the page and tells the user when access is denied or the page is missing', async () => {
    for (const access of ['denied', 'missing'] as PageAccess[]) {
      const deps = dependencies(() => Promise.resolve(access))
      await createDeepLinkNavigator(deps)(NEWS)
      expect(deps.go).not.toHaveBeenCalled()
      expect(deps.notify).toHaveBeenCalledWith(access)
    }
  })

  it('opens the page as before when the check gives no answer', async () => {
    const deps = dependencies(() => Promise.resolve('unknown'))
    await createDeepLinkNavigator(deps)(NEWS)
    expect(deps.go).toHaveBeenCalledWith(NEWS)
  })

  it('opens only the latest notification', async () => {
    let finishFirst: (access: PageAccess) => void = () => undefined
    const deps = dependencies((url) =>
      url === NEWS
        ? new Promise<PageAccess>((resolve) => (finishFirst = resolve))
        : Promise.resolve('allowed')
    )
    const open = createDeepLinkNavigator(deps)
    const first = open(NEWS)
    await open(OTHER)
    finishFirst('allowed')
    await first
    expect(deps.go).toHaveBeenCalledTimes(1)
    expect(deps.go).toHaveBeenCalledWith(OTHER)
  })

  it('cancels a pending check and removes the message for a notification shown on the page', async () => {
    let finish: (access: PageAccess) => void = () => undefined
    const deps = dependencies(() => new Promise<PageAccess>((resolve) => (finish = resolve)))
    const open = createDeepLinkNavigator(deps)
    const pending = open(NEWS)
    await open(null)
    finish('denied')
    await pending
    expect(deps.clear).toHaveBeenCalledTimes(2)
    expect(deps.go).not.toHaveBeenCalled()
    expect(deps.notify).not.toHaveBeenCalled()
  })
})

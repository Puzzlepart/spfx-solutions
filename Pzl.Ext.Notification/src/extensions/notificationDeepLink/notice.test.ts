import { NOTICE_TEXTS, removeNotice, showNotice } from './notice'

const notice = (): HTMLElement | null => document.querySelector('[role="alert"]')

describe('notice', () => {
  afterEach(() => removeNotice())

  it('tells the user that access was denied', () => {
    showNotice('denied')
    expect(notice()?.textContent).toContain(NOTICE_TEXTS.denied)
  })

  it('shows one message at a time', () => {
    showNotice('denied')
    showNotice('missing')
    expect(document.querySelectorAll('[role="alert"]')).toHaveLength(1)
    expect(notice()?.textContent).toContain(NOTICE_TEXTS.missing)
  })

  it('is closed with its button', () => {
    showNotice('denied')
    notice()?.querySelector('button')?.click()
    expect(notice()).toBeNull()
  })

  it('shows nothing for a page that was opened', () => {
    showNotice('allowed')
    showNotice('unknown')
    expect(notice()).toBeNull()
  })
})

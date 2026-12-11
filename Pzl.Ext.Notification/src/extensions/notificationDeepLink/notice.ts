import type { PageAccess } from './pageAccess'

/**
 * A short message at the bottom of the window when the customizer does not
 * open the page of a notification. It sits at the bottom so it does not cover
 * the announcement banner at the top. Plain DOM, so the customizer stays small.
 */

const NOTICE_ID = 'pzl-notification-deeplink-notice'

/**
 * The message for each result of the access check that stops the navigation
 */
export const NOTICE_TEXTS: Partial<Record<PageAccess, string>> = {
  denied:
    'Du har ikke tilgang til nyheten i varselet. Spør eieren av området hvis du trenger tilgang.',
  missing: 'Nyheten i varselet finnes ikke, eller du har ikke tilgang til den.'
}

/**
 * Removes the message, if it is shown
 */
export function removeNotice(): void {
  document.getElementById(NOTICE_ID)?.remove()
}

/**
 * Shows the message for a page the user cannot open, until the user closes
 * it or opens another notification
 *
 * @param access Result of the access check
 */
export function showNotice(access: PageAccess): void {
  const text = NOTICE_TEXTS[access]
  if (!text) return
  removeNotice()

  const notice = document.createElement('div')
  notice.id = NOTICE_ID
  notice.setAttribute('role', 'alert')
  Object.assign(notice.style, {
    position: 'fixed',
    bottom: '24px',
    left: '50%',
    transform: 'translateX(-50%)',
    zIndex: '1000000',
    boxSizing: 'border-box',
    width: 'calc(100% - 32px)',
    maxWidth: '560px',
    display: 'flex',
    alignItems: 'flex-start',
    gap: '12px',
    padding: '12px 12px 12px 16px',
    background: '#fff4ce',
    border: '1px solid #e8c900',
    borderRadius: '4px',
    boxShadow: '0 8px 16px rgba(0, 0, 0, 0.14)',
    color: '#242424',
    fontFamily: 'Segoe UI, system-ui, -apple-system, sans-serif',
    fontSize: '14px',
    lineHeight: '20px'
  })

  const message = document.createElement('span')
  message.textContent = text
  message.style.flex = '1'

  const close = document.createElement('button')
  close.type = 'button'
  close.textContent = '×'
  close.title = 'Lukk'
  close.setAttribute('aria-label', 'Lukk meldingen')
  Object.assign(close.style, {
    border: 'none',
    background: 'transparent',
    color: 'inherit',
    cursor: 'pointer',
    fontSize: '20px',
    lineHeight: '20px',
    padding: '0 4px'
  })
  close.addEventListener('click', removeNotice)

  notice.appendChild(message)
  notice.appendChild(close)
  document.body.appendChild(notice)
}

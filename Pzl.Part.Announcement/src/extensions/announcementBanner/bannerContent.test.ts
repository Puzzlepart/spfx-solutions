import { hasBannerContent } from './bannerContent'

const banner = { id: '1', showAsBanner: true }
const other = { id: '2', showAsBanner: false }

describe('hasBannerContent', () => {
  it('shows the banner when an announcement is marked as banner', () => {
    expect(hasBannerContent([banner, other])).toBe(true)
  })

  it('shows nothing without banners or a deep link', () => {
    expect(hasBannerContent([other])).toBe(false)
    expect(hasBannerContent([])).toBe(false)
  })

  it('opens the announcement of a deep link, marked as banner or not', () => {
    expect(hasBannerContent([other], '2')).toBe(true)
  })

  it('shows nothing for a deep link to an announcement the user cannot see', () => {
    expect(hasBannerContent([other], '3')).toBe(false)
    expect(hasBannerContent([other], null)).toBe(false)
  })
})

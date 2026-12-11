/**
 * The strings for unit tests. SPFx loads `AnnouncementStrings` as an AMD
 * module, which Jest cannot, so `config/jest.config.json` maps it to this file.
 */
let strings: unknown
const scope = globalThis as any
scope.define = (_dependencies: string[], factory: () => unknown) => {
  strings = factory()
}
require('../Announcement/loc/nb-no.js')
delete scope.define

export default strings

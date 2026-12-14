import { groupClaimKeys, parseConfiguredGroups } from './notificationGroups'

const A = '375d530d-1776-480d-b2b1-f2cec2f38862'
const B = '0f3c1a2b-4d5e-4f60-8a9b-0c1d2e3f4a5b'

describe('parseConfiguredGroups', () => {
  it('reads one group ID per line, with the name written next to it', () => {
    expect(
      parseConfiguredGroups([
        `${A}  Pilot Svaneposten (redaktører)\nAlle ansatte: ${B.toUpperCase()}`
      ])
    ).toEqual([
      { id: A, writtenName: 'Pilot Svaneposten (redaktører)' },
      { id: B, writtenName: 'Alle ansatte' }
    ])
  })

  it('reads IDs without a name, and skips lines without an ID', () => {
    expect(parseConfiguredGroups([`${A}\n\nSe Entra\n${B} – `])).toEqual([
      { id: A, writtenName: null },
      { id: B, writtenName: null }
    ])
  })

  it('takes no name on a line with several IDs, and each group once across rows', () => {
    expect(parseConfiguredGroups([`${A}, ${B} Begge`, null, `${A} Pilot`])).toEqual([
      { id: A, writtenName: null },
      { id: B, writtenName: null }
    ])
  })
})

describe('groupClaimKeys', () => {
  it('gives the claims keys of a security group and a Microsoft 365 group', () => {
    expect(groupClaimKeys(A)).toEqual([
      `c:0t.c|tenant|${A}`,
      `c:0o.c|federateddirectoryclaimprovider|${A}`
    ])
  })
})

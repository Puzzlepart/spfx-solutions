/**
 * A recipient group in «Standard mottakergrupper» of the notification
 * configuration
 */
export interface IConfiguredGroup {
  /**
   * Entra object ID, lower case
   */
  id: string
  /**
   * Name written next to the ID on the same line, if any
   */
  writtenName: string | null
}

const GUID = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/gi

/**
 * Separators and spaces around a name written next to a group ID
 */
const SEPARATORS = /^[\s\-–—:;,|]+|[\s\-–—:;,|]+$/g

/**
 * Reads the groups from «Standard mottakergrupper». The notification service
 * uses every GUID in the field and ignores other text, so admins can write the
 * group's name next to its ID, one group per line. That name is kept as a
 * fallback for when the group cannot be looked up. On a line with more than
 * one ID, no name is taken.
 *
 * @param text Values of the field, one per configuration row
 */
export function parseConfiguredGroups(text: Array<string | null | undefined>): IConfiguredGroup[] {
  const groups: IConfiguredGroup[] = []
  for (const line of text.join('\n').split(/\r?\n/)) {
    const ids = line.match(GUID) ?? []
    // A name is only clear when the line has one group
    const name =
      ids.length === 1 ? line.split(ids[0]).map((part) => part.replace(SEPARATORS, '')) : []
    for (const match of ids) {
      const id = match.toLowerCase()
      if (groups.some((group) => group.id === id)) continue
      groups.push({ id, writtenName: name[1] || name[0] || null })
    }
  }
  return groups
}

/**
 * Claims keys the people picker can resolve an Entra group by: a security
 * group, then a Microsoft 365 group
 *
 * @param id Entra object ID of the group
 */
export function groupClaimKeys(id: string): string[] {
  return [`c:0t.c|tenant|${id}`, `c:0o.c|federateddirectoryclaimprovider|${id}`]
}

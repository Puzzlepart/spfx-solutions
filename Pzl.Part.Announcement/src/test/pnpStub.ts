/**
 * Stands in for PnPjs (`@pnp/sp` and its sub-modules) in Jest, which runs
 * CommonJS and cannot load PnPjs' ES modules. Tests replace the members they
 * use on the service under test.
 */
export const spfi = (): { using: () => object } => ({ using: () => ({}) })
export const SPFx = (): undefined => undefined
export const PrincipalType = { User: 1, All: 15 }
export const PrincipalSource = { All: 15 }
export const PermissionKind = { AddListItems: 2, EditListItems: 3 }

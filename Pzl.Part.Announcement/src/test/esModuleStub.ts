/**
 * Stands in for the packages that are ES modules only (`react-markdown`,
 * `rehype-raw`), which Jest cannot load, see `config/jest.config.json`.
 * Renders nothing.
 */
const stub = (): null => null

export default stub

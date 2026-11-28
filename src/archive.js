import { readZip, writeZip } from './vendor/zip.js'
export { writeZip }
/** Validate and consume the same strict ZIP directory. */
export function safeReadZip(bytes) {
  try { return readZip(bytes) }
  catch (error) { throw Object.assign(new Error(error.message), { code: 'bad-workbook' }) }
}

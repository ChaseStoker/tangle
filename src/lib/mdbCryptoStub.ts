// Stands in for create-hash and browserify-aes in the browser build (see
// vite.config.ts). mdb-reader needs them only for password-protected or
// encrypted databases, and they pull in Node polyfills (stream, process) that
// break the page. Tangle opens unencrypted databases only.

function unsupported(): never {
  throw new Error('Password-protected or encrypted Access databases are not supported. Remove the password in Access and try again.');
}

export default unsupported;
export const createDecipheriv = unsupported;

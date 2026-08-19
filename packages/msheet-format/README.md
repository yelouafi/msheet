# @msheet/msheet-format

Lossless native `.msheet` serialization for `WorkbookDocument`. This package
owns the JSON envelope, versioning, validation, and migrations. It also exposes
`msheetFormatAdapter` for the generic byte-oriented adapter contract.

Browser file selection, downloads, and local persistence remain app-owned.

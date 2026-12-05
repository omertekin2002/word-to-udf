# LibreOffice-saved fixtures

Documents saved by LibreOffice rather than built in code, to keep another producer's XML under test
(`tests/libreoffice.test.js`). They hold the same synthetic text as the fixtures they come from:
every name, number and address is an invented placeholder. Never put real personal data in them.

- `dava-dilekcesi.docx`: the `dava dilekçesi` fixture from `tests/fixtures/petitions.js`, saved by
  LibreOffice 26.2.6.3 (Linux x86_64) through ODT. LibreOffice writes a `w:sym` check box with its run's
  `w:rFonts` set to Wingdings, where Word leaves the run's font alone.

## Regenerating

From the repository root, with `out` an empty scratch directory:

```sh
node -e "require('./tests/fixtures/petitions').petitions[0].build().then(b => require('fs').writeFileSync('out/word/dava-dilekcesi.docx', b))"
soffice -env:UserInstallation=file://$PWD/out/profile --headless --convert-to odt --outdir out/odt out/word/dava-dilekcesi.docx
soffice -env:UserInstallation=file://$PWD/out/profile --headless --convert-to 'docx:MS Word 2007 XML' --outdir out/docx out/odt/dava-dilekcesi.odt
cp out/docx/dava-dilekcesi.docx tests/fixtures/libreoffice/
```

(`mkdir -p out/word` first.) The separate `-env:UserInstallation` profile keeps the conversion from
touching or waiting on a running LibreOffice.

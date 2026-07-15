const PizZip = require('pizzip')
const Docxtemplater = require('docxtemplater')
const fs = require('fs')

const zip = new PizZip()

zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`)

zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`)

zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`)

zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r>
        <w:t>SURAT KETERANGAN</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:t>Yang bertanda tangan di bawah ini, menerangkan bahwa:</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:t>Nama: {{nama}}</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:t>Jabatan: {{jabatan}}</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:t>Tanggal: {{tanggal}}</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:t>Demikian surat ini dibuat untuk digunakan sebagaimana mestinya.</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:t>{{penutup}}</w:t>
      </w:r>
    </w:p>
  </w:body>
</w:document>`)

const buf = zip.generate({ type: 'nodebuffer' })
fs.writeFileSync('sample-template.docx', buf)
console.log('sample-template.docx created!')

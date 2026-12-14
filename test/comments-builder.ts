/** Word documents with comments, for tests (in its own module: a test file imported runs its tests again) */
import { rebuildZip } from '../src/core/zipwrite'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'

/** a document the way Word writes comments: a thread with a reply, a resolved one spanning two paragraphs, one without a range */
export function wordDocx(opts: { extended?: boolean; body?: (ref: (id: number) => string) => string } = {}): Promise<Blob> {
  const ext = opts.extended ?? true
  const files = new Map<string, string>()
  files.set(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>${ext ? '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/><Override PartName="/word/commentsIds.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"/>' : ''}</Types>`,
  )
  files.set('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)
  files.set(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>${ext ? '<Relationship Id="rId10" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="rId11" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>' : ''}</Relationships>`,
  )
  const ref = (id: number) => `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`
  files.set(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W} ${W14}><w:body>` +
      (opts.body?.(ref) ??
      `<w:p w14:paraId="00000001"><w:r><w:t xml:space="preserve">Hello </w:t></w:r><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t>brave new</w:t></w:r><w:commentRangeEnd w:id="0"/>${ref(0)}<w:commentRangeEnd w:id="1"/>${ref(1)}<w:r><w:t xml:space="preserve"> </w:t></w:r><w:commentRangeStart w:id="3"/><w:r><w:t>world</w:t></w:r>${ref(2)}</w:p>` +
      `<w:p w14:paraId="00000002"><w:r><w:t>Second</w:t></w:r><w:commentRangeEnd w:id="3"/>${ref(3)}<w:r><w:t xml:space="preserve"> line</w:t></w:r></w:p>` +
      `<w:p w14:paraId="00000003"><w:r><w:t>Third</w:t></w:r></w:p>`) +
      `<w:sectPr/></w:body></w:document>`,
  )
  const cm = (id: number, author: string, para: string, text: string) =>
    `<w:comment w:id="${id}" w:author="${author}" w:date="2026-11-01T10:0${id}:00Z" w:initials="${author[0]}"><w:p w14:paraId="${para}" w14:textId="77777777"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`
  files.set(
    'word/comments.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${W} ${W14}>${cm(0, 'Ann', 'AAAA0001', 'Is this right?')}${cm(1, 'Bob', 'AAAA0002', 'Yes')}${cm(2, 'Ann', 'AAAA0003', 'Point')}${cm(3, 'Cid', 'AAAA0004', 'Spans two')}</w:comments>`,
  )
  if (ext) {
    files.set(
      'word/commentsExtended.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="AAAA0001" w15:done="0"/><w15:commentEx w15:paraId="AAAA0002" w15:paraIdParent="AAAA0001" w15:done="0"/><w15:commentEx w15:paraId="AAAA0003" w15:done="0"/><w15:commentEx w15:paraId="AAAA0004" w15:done="1"/></w15:commentsEx>`,
    )
    files.set(
      'word/commentsIds.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"><w16cid:commentId w16cid:paraId="AAAA0001" w16cid:durableId="1A2B3C01"/><w16cid:commentId w16cid:paraId="AAAA0002" w16cid:durableId="1A2B3C02"/><w16cid:commentId w16cid:paraId="AAAA0003" w16cid:durableId="1A2B3C03"/><w16cid:commentId w16cid:paraId="AAAA0004" w16cid:durableId="1A2B3C04"/></w16cid:commentsIds>`,
    )
  }
  return rebuildZip(null, files as Map<string, string>, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
}

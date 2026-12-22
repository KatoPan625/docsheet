// @vitest-environment happy-dom
import { expect, it } from 'vitest'
import { cssString, wordMargins } from './wordMargins'

const xml = (body: string) => new DOMParser().parseFromString(
  '<w:root xmlns:w="urn:word" xmlns:r="urn:rels">' + body + '</w:root>', 'application/xml',
)

it('escapes CSS strings including line breaks and closing style tags', () => {
  expect(cssString('"x\\\n</style>')).toBe('"\\22 x\\5c \\a \\3c /style\\3e "')
})

it('uses live page counters, skips cached values and clears missing first-page boxes', () => {
  const section = xml('<w:footerReference w:type="default" r:id="f"/><w:titlePg/>').documentElement
  const footer = xml('<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r>' +
    '<w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText>' +
    '<w:fldChar w:fldCharType="separate"/><w:t>99</w:t><w:fldChar w:fldCharType="end"/>' +
    '<w:t>/</w:t></w:r><w:fldSimple w:instr="NUMPAGES"><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>')
  const { boxes, first } = wordMargins(section, new Map([['f', footer]]))
  expect(boxes).toContain('@bottom-right { content: counter(page) "/" counter(pages);')
  expect(first).toContain('@bottom-right { content: none;')
})

it('omits tables and images and keeps plain text', () => {
  const section = xml('<w:headerReference w:type="default" r:id="h"/>').documentElement
  const header = xml('<w:tbl><w:p><w:r><w:t>skip</w:t></w:r></w:p></w:tbl>' +
    '<w:p><w:r><w:drawing/><w:t>Thử</w:t></w:r></w:p>')
  const { boxes, note } = wordMargins(section, new Map([['h', header]]))
  expect(boxes).toContain('@top-left { content: "Thử";')
  expect(note).toContain('ảnh và bảng')
})

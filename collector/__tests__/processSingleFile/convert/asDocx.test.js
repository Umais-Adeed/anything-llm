/* eslint-env jest, node */
const fs = require("fs");
const os = require("os");
const path = require("path");
const JSZip = require("jszip");

jest.mock("../../../utils/files", () => ({
  createdDate: () => "2026-01-01",
  trashFile: jest.fn(),
  writeToServerDocuments: jest.fn(({ data }) => data),
}));

const asDocX = require("../../../processSingleFile/convert/asDocx");

let dir;
beforeAll(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "asDocx-"));
  jest.spyOn(console, "log").mockImplementation(() => {});
  jest.spyOn(console, "error").mockImplementation(() => {});
});
afterAll(() => {
  fs.rmSync(dir, { recursive: true, force: true });
  jest.restoreAllMocks();
});

async function textOf(filename, parts) {
  const zip = new JSZip();
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml);
  const fullFilePath = path.join(dir, filename);
  fs.writeFileSync(
    fullFilePath,
    await zip.generateAsync({ type: "nodebuffer" })
  );
  const result = await asDocX({
    fullFilePath,
    filename,
    options: { absolutePath: true },
  });
  return result.success ? result.documents[0].pageContent : result.reason;
}

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const p = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const docx = (body) => ({
  "[Content_Types].xml": "<Types/>",
  "word/document.xml": `<w:document ${W}><w:body>${body}</w:body></w:document>`,
  "word/_rels/document.xml.rels":
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="r1" Type="${REL}/footnotes" Target="footnotes.xml"/>` +
    `<Relationship Id="r2" Type="${REL}/endnotes" Target="endnotes.xml"/></Relationships>`,
  "word/footnotes.xml": `<w:footnotes ${W}><w:footnote w:id="1">${p("Excludes tax.")}</w:footnote></w:footnotes>`,
  "word/endnotes.xml": `<w:endnotes ${W}><w:endnote w:id="1">${p("Audited in May.")}</w:endnote></w:endnotes>`,
});

describe("asDocx", () => {
  it("keeps footnotes and endnotes", async () => {
    const text = await textOf(
      "report.docx",
      docx(
        '<w:p><w:r><w:t>Revenue</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>' +
          '<w:r><w:t> rose.</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>' +
          p("End.")
      )
    );
    expect(text).toBe(
      "Revenue[1] rose.[2]\n\nEnd.\n\n[1] Excludes tax.\n\n[2] Audited in May.\n\n"
    );
  });

  it("leaves a document without note references unchanged", async () => {
    expect(await textOf("plain.docx", docx(p("One") + p("Two")))).toBe(
      "One\n\nTwo\n\n"
    );
  });
});

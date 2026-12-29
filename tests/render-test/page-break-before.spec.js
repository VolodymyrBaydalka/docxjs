describe("Page break before a paragraph", () => {
  async function pages(firstProps) {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/_rels/document.xml.rels", `
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
      </Relationships>`);
    zip.file("word/styles.xml", `
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Chapter">
          <w:pPr><w:pageBreakBefore/></w:pPr>
        </w:style>
      </w:styles>`);
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p><w:pPr>${firstProps}</w:pPr><w:r><w:t>First</w:t></w:r></w:p>
          <w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>Third</w:t></w:r></w:p>
        </w:body>
      </w:document>`);

    const div = document.createElement("div");
    await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);
    return Array.from(div.querySelectorAll("section.docx"), page => page.textContent.trim());
  }

  it("keeps the first paragraph on page one and honors later breaks", async () => {
    expect(await pages("<w:pageBreakBefore/>")).toEqual(["First", "Second", "Third"]);
  });

  it("also handles a page break inherited from the first paragraph's style", async () => {
    expect(await pages('<w:pStyle w:val="Chapter"/>')).toEqual(["First", "Second", "Third"]);
  });
});

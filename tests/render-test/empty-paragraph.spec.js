describe("Empty paragraphs", () => {
  it("uses a full line of the paragraph's height without adding text", async () => {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    const spacing = '<w:pPr><w:spacing w:line="480" w:lineRule="auto"/></w:pPr>';
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p>${spacing}</w:p>
          <w:p>${spacing}<w:r><w:t>Text</w:t></w:r></w:p>
        </w:body>
      </w:document>`);

    const div = document.createElement("div");
    document.body.appendChild(div);
    try {
      await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div, null, {
        className: "empty-paragraph-test"
      });
      const [empty, filled] = div.querySelectorAll("p");
      expect(filled.offsetHeight).toBeGreaterThan(0);
      expect(empty.offsetHeight).toBe(filled.offsetHeight);
      expect(empty.textContent).toBe("");
      expect(filled.textContent).toBe("Text");
    } finally {
      div.remove();
    }
  });
});

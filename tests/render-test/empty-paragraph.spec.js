describe("Empty paragraphs", () => {
  const spacing = '<w:spacing w:line="480" w:lineRule="auto"/>';
  const font = '<w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="48"/></w:rPr>';
  const paragraph = (content, mark = "") =>
    `<w:p><w:pPr>${spacing}${mark}</w:pPr>${content}</w:p>`;

  async function render(body, check) {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/_rels/document.xml.rels", `
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
      </Relationships>`);
    zip.file("word/styles.xml", `
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Large">${font}</w:style>
      </w:styles>`);
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>${body}</w:body>
      </w:document>`);

    const div = document.createElement("div");
    document.body.appendChild(div);
    try {
      await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div, null, {
        className: "empty-paragraph-test"
      });
      check([...div.querySelectorAll("p")]);
    } finally {
      div.remove();
    }
  }

  it("uses the paragraph mark's font for empty lines and preserves bookmarks", async () => {
    const bookmark = '<w:bookmarkStart w:id="1" w:name="anchor"/><w:bookmarkEnd w:id="1"/>';
    const body = [
      paragraph(`<w:r>${font}<w:t>中</w:t></w:r>`),
      paragraph("", font),
      paragraph("<w:r/>", font),
      paragraph("<w:r><w:t/></w:r>", font),
      paragraph(bookmark, font),
      paragraph(`<w:r>${font}</w:r>`),
      paragraph("", '<w:pStyle w:val="Large"/>')
    ].join("");

    await render(body, ([filled, ...lines]) => {
      expect(filled.offsetHeight).toBeGreaterThan(0);
      expect(lines[3].querySelector("#anchor")).not.toBeNull();
      for (const line of lines) {
        expect(line.offsetHeight).toBe(filled.offsetHeight);
        expect(line.textContent).toBe("");
        expect(getComputedStyle(line.querySelector("span:last-child") ?? line).fontFamily)
          .toBe(getComputedStyle(filled.querySelector("span")).fontFamily);
      }
    });
  });

  it("leaves existing text, line breaks and page-break fragments alone", async () => {
    const body = [
      paragraph(""),
      paragraph("<w:r><w:t>Text</w:t></w:r>", font),
      paragraph("<w:r><w:br/></w:r>", font),
      paragraph('<w:r><w:br w:type="page"/></w:r><w:r><w:t>Next</w:t></w:r>', font)
    ].join("");

    await render(body, ([empty, filled, broken, fragment, next]) => {
      expect(empty.offsetHeight).toBe(filled.offsetHeight);
      expect(empty.textContent).toBe("");
      expect(filled.innerHTML).toBe("<span>Text</span>");
      expect(broken.querySelectorAll("br").length).toBe(1);
      expect(fragment.childNodes.length).toBe(0);
      expect(next.textContent).toBe("Next");
    });
  });
});

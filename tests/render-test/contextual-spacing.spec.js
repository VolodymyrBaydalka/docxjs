describe("Contextual spacing", () => {
  it("removes only the margins facing a paragraph of the same style", async () => {
    const zip = new JSZip();
    const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/_rels/document.xml.rels", `
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
      </Relationships>`);
    zip.file("word/styles.xml", `
      <w:styles xmlns:w="${ns}">
        <w:docDefaults><w:pPrDefault><w:pPr>
          <w:spacing w:before="120" w:after="180"/>
        </w:pPr></w:pPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="List">
          <w:pPr><w:contextualSpacing/></w:pPr>
        </w:style>
        <w:style w:type="paragraph" w:styleId="Body"/>
        <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
          <w:pPr><w:contextualSpacing/></w:pPr>
        </w:style>
      </w:styles>`);

    const paragraph = (style, props = "") => `
      <w:p><w:pPr><w:pStyle w:val="${style}"/>${props}</w:pPr><w:r><w:t>Text</w:t></w:r></w:p>`;
    zip.file("word/document.xml", `
      <w:document xmlns:w="${ns}"><w:body>
        ${paragraph("List")}
        ${paragraph("List")}
        ${paragraph("Body")}
        ${paragraph("Body", "<w:contextualSpacing/>")}
        ${paragraph("List", '<w:contextualSpacing w:val="0"/>')}
        ${paragraph("List")}
        <w:p><w:r><w:t>Default</w:t></w:r></w:p>
        ${paragraph("Normal")}
      </w:body></w:document>`);

    const div = document.createElement("div");
    document.body.appendChild(div);
    try {
      await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);
      const margins = Array.from(div.querySelectorAll("p"), p => {
        const style = getComputedStyle(p);
        return [style.marginTop, style.marginBottom];
      });
      expect(margins).toEqual([
        ["8px", "0px"], ["0px", "12px"],
        ["8px", "12px"], ["0px", "12px"],
        ["8px", "12px"], ["0px", "12px"],
        ["8px", "0px"], ["0px", "12px"]
      ]);
    } finally {
      div.remove();
    }
  });
});

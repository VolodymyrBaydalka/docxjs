describe("First-line indentation", () => {
  it("uses the character count even when a fallback in twips is present", async () => {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    const paragraph = attrs => `
      <w:p><w:pPr><w:ind ${attrs}/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>`;
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          ${paragraph('w:firstLineChars="200" w:firstLine="31680"')}
          ${paragraph('w:firstLineChars="150"')}
          ${paragraph('w:firstLineChars="0" w:firstLine="480"')}
          ${paragraph('w:firstLine="629"')}
          ${paragraph('w:hanging="240"')}
        </w:body>
      </w:document>`);

    const div = document.createElement("div");
    await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);

    const indents = Array.from(div.querySelectorAll("p"), p => p.style.textIndent);
    expect(indents).toEqual(["2em", "1.5em", "0em", "31.45pt", "-12pt"]);
  });
});

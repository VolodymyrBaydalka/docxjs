describe("Picture descriptions", () => {
  it("uses the drawing description or falls back to the picture description", async () => {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/_rels/document.xml.rels", `
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pixel.svg"/>
      </Relationships>`);
    zip.file("word/media/pixel.svg", '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>');

    const picture = (id, drawing, image) => `
      <w:r><w:drawing><wp:inline>
        <wp:docPr id="${id}" name="Picture ${id}" ${drawing}/>
        <a:graphic><a:graphicData><pic:pic>
          <pic:nvPicPr><pic:cNvPr id="${id}" name="pixel.svg" ${image}/></pic:nvPicPr>
          <pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill>
          <pic:spPr/>
        </pic:pic></a:graphicData></a:graphic>
      </wp:inline></w:drawing></w:r>`;
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body><w:p>
          ${picture(1, 'descr="A &amp; B"', 'descr="Fallback"')}
          ${picture(2, '', 'descr="Photo"')}
          ${picture(3, 'descr=""', 'descr="Fallback"')}
          ${picture(4, '', '')}
        </w:p></w:body>
      </w:document>`);

    const div = document.createElement("div");
    await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div, null, { useBase64URL: true });

    const alts = Array.from(div.querySelectorAll("img"), img => img.getAttribute("alt"));
    expect(alts).toEqual(["A & B", "Photo", "", null]);
  });
});

describe("Cropped pictures", () => {
  async function renderPicture(rotation) {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/_rels/document.xml.rels", `
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pixel.svg"/>
      </Relationships>`);
    zip.file("word/media/pixel.svg", '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>');
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body><w:p><w:r><w:drawing><wp:inline>
          <wp:extent cx="2743200" cy="1371600"/>
          <a:graphic><a:graphicData><pic:pic>
            <pic:blipFill>
              <a:blip r:embed="rId1"/>
              <a:srcRect l="35000" t="10000" r="5000" b="40000"/>
            </pic:blipFill>
            <pic:spPr><a:xfrm rot="${rotation * 60000}">
              <a:ext cx="2743200" cy="1371600"/>
            </a:xfrm></pic:spPr>
          </pic:pic></a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p></w:body>
      </w:document>`);

    const div = document.createElement("div");
    await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div, null, { useBase64URL: true });
    return div.querySelector("img");
  }

  for (const rotation of [0, 90]) {
    it(`centers the visible crop in the frame at ${rotation} degrees`, async () => {
      const img = await renderPicture(rotation);
      document.body.appendChild(img);
      try {
        const matrix = new DOMMatrix(getComputedStyle(img).transform);
        // The crop runs from 35% to 95% horizontally and 10% to 60% vertically.
        // Its center relative to the image center should map to the frame center.
        const center = matrix.transformPoint({ x: img.offsetWidth * 0.15, y: -img.offsetHeight * 0.15 });
        expect(center.x).toBeCloseTo(0, 2);
        expect(center.y).toBeCloseTo(0, 2);
      } finally {
        img.remove();
      }
    });
  }
});

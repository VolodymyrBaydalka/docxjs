describe("VML text boxes", () => {
  it("renders text over the shape instead of inside an SVG geometry element", async () => {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    const shape = tag => `
      <v:${tag} fillcolor="#009989" style="width:165.6pt;height:17pt">
        <v:textbox><w:txbxContent>
          <w:p><w:r><w:t>Product Description</w:t></w:r></w:p>
        </w:txbxContent></v:textbox>
      </v:${tag}>`;
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
        <w:body><w:p><w:r><w:pict>
          ${shape("rect")}
          ${shape("oval")}
          <v:rect fillcolor="red"/>
        </w:pict></w:r></w:p></w:body>
      </w:document>`);

    const div = document.createElement("div");
    document.body.appendChild(div);
    try {
      await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);
      await new Promise(requestAnimationFrame);

      const boxes = div.querySelectorAll("foreignObject");
      expect(boxes.length).toBe(2);
      for (const box of boxes) {
        const text = box.querySelector("p");
        expect(text.textContent).toBe("Product Description");
        expect(text.getBoundingClientRect().width).toBeGreaterThan(0);
        expect(text.getBoundingClientRect().height).toBeGreaterThan(0);
        expect(box.previousElementSibling?.getAttribute("fill")).toBe("#009989");
      }
      expect(div.querySelector('svg > rect[fill="red"]')).not.toBeNull();
    } finally {
      div.remove();
    }
  });
});

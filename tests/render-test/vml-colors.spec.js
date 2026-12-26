describe("VML colors", () => {
  it("removes the Word color index from SVG fills and strokes", async () => {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
        <w:body><w:p><w:r><w:pict>
          <v:rect fillcolor="#4472c4 [3204]"><v:stroke color="#ED7D31 [3205]"/></v:rect>
          <v:oval fillcolor="red"><v:stroke color="#4472c4"/></v:oval>
        </w:pict></w:r></w:p></w:body>
      </w:document>`);

    const div = document.createElement("div");
    await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);

    expect(div.querySelector("rect").getAttribute("fill")).toBe("#4472c4");
    expect(div.querySelector("rect").getAttribute("stroke")).toBe("#ED7D31");
    expect(div.querySelector("ellipse").getAttribute("fill")).toBe("red");
    expect(div.querySelector("ellipse").getAttribute("stroke")).toBe("#4472c4");
  });
});

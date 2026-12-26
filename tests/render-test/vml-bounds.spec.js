describe("VML drawing bounds", () => {
  it("keeps negative coordinates inside the SVG viewport", async () => {
    const zip = new JSZip();
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
        <w:body><w:p><w:r><w:pict>
          <v:line from="-80,-50" to="-53,-28"/>
          <v:line from="-10,-5" to="20,15"/>
          <v:line from="5,10" to="20,30"/>
          <v:line from="-10,0" to="10,0"/>
        </w:pict></w:r></w:p></w:body>
      </w:document>`);

    const div = document.createElement("div");
    document.body.appendChild(div);
    try {
      await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);
      await new Promise(requestAnimationFrame);

      const [negative, mixed, positive, horizontal] = div.querySelectorAll("svg");
      expect(negative.getAttribute("width")).toBe("80");
      expect(negative.getAttribute("height")).toBe("50");
      expect(negative.getAttribute("viewBox")).toBe("-80 -50 80 50");
      expect(mixed.getAttribute("viewBox")).toBe("-10 -5 30 20");
      expect(positive.getAttribute("width")).toBe("20");
      expect(positive.getAttribute("height")).toBe("30");
      expect(positive.hasAttribute("viewBox")).toBeFalse();
      expect(horizontal.getAttribute("viewBox")).toBe("-10 0 20 1");
    } finally {
      div.remove();
    }
  });
});

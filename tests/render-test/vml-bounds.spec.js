describe("VML drawing bounds", () => {
  it("keeps VML strokes visible without rescaling them", async () => {
    const zip = new JSZip();
    const line = (from, to, style = "") =>
      `<v:line from="${from}" to="${to}" style="${style}"><v:stroke color="red" weight="2px"/></v:line>`;
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:v="urn:schemas-microsoft-com:vml">
        <w:body><w:p><w:r><w:pict>
          ${line("-80,-50", "-53,-28")}
          ${line("-10,-5", "20,15")}
          ${line("5,10", "20,30")}
          ${line("-10,0", "10,0", "height:0pt")}
          ${line("-10,-5", "20,15", "width:90px;height:70px")}
          ${line("0,0", "20,0")}
          ${line("0,0", "0,20", "width:0px")}
        </w:pict></w:r></w:p></w:body>
      </w:document>`);

    const div = document.createElement("div");
    document.body.appendChild(div);
    try {
      await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div);
      await new Promise(requestAnimationFrame);

      const drawings = div.querySelectorAll("svg");
      const [negative, mixed, positive, horizontal, styled] = drawings;
      expect(drawings.length).toBe(7);
      for (const svg of drawings) {
        const stroke = svg.querySelector("line");
        const original = stroke.getBBox();
        const box = svg.getBoundingClientRect();
        const bounds = stroke.getBoundingClientRect();
        expect(getComputedStyle(stroke).stroke).not.toBe("none");
        expect(box.width).toBeGreaterThan(0);
        expect(box.height).toBeGreaterThan(0);
        expect(bounds.left - box.left).toBeCloseTo(Math.max(0, original.x));
        expect(bounds.top - box.top).toBeCloseTo(Math.max(0, original.y));
        expect(bounds.width).toBeCloseTo(original.width);
        expect(bounds.height).toBeCloseTo(original.height);
      }

      expect(negative.getAttribute("width")).toBe("80");
      expect(negative.getAttribute("height")).toBe("50");
      expect(negative.getAttribute("viewBox")).toBe("-80 -50 80 50");
      expect(mixed.getAttribute("viewBox")).toBe("-10 -5 30 20");
      expect(positive.getAttribute("width")).toBe("20");
      expect(positive.getAttribute("height")).toBe("30");
      expect(positive.hasAttribute("viewBox")).toBeFalse();
      expect(horizontal.getAttribute("viewBox")).toBe("-10 0 20 1");
      expect(styled.getBoundingClientRect().width).toBe(90);
    } finally {
      div.remove();
    }
  });
});

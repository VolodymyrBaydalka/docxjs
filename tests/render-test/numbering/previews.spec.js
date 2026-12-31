describe("List numbering across previews", () => {
  for (const inWrapper of [false, true]) {
    it(`keeps each document's starting number with inWrapper=${inWrapper}`, async () => {
      const file = await fetch("/base/tests/render-test/numbering/document.docx").then(r => r.blob());
      const container = document.createElement("div");
      document.body.appendChild(container);
      try {
        for (const start of [1, 5]) {
          const model = await docx.parseAsync(file);
          const level = model.numberingPart.domNumberings.find(n => !n.bullet && n.levelText);
          level.start = start;
          const nodes = await docx.renderDocument(model, { inWrapper });
          const preview = document.createElement("div");
          preview.append(...nodes);
          container.append(preview);
        }
        const pages = container.querySelectorAll("div > section:first-of-type");
        expect(pages.length).toBe(2);
        const first = getComputedStyle(pages[0]).counterReset.split(" ");
        const second = getComputedStyle(pages[1]).counterReset.split(" ");
        expect(first[0]).toEqual(second[0]);
        expect(first[1]).toEqual("0");
        expect(second[1]).toEqual("4");
      } finally {
        container.remove();
      }
    });
  }
});

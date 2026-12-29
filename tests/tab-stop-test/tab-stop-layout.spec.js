describe("tab stop layout", function () {
    const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const inch = 96;

    const run = text => text === "\t" ? `<w:r><w:tab/></w:r>` : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const paragraph = (pPr, text) => `<w:p><w:pPr>${pPr}</w:pPr>${text.split(/(\t)/).filter(x => x).map(run).join("")}</w:p>`;
    const tabs = (...stops) => `<w:tabs>${stops.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos}"/>`).join("")}</w:tabs>`;

    async function render(body, stylePPr = "") {
        const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const type = "application/vnd.openxmlformats-officedocument.wordprocessingml";
        const zip = new JSZip();

        zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${type}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${type}.settings+xml"/></Types>`);
        zip.file("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`);
        zip.file("word/_rels/document.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${rel}/settings" Target="settings.xml"/></Relationships>`);
        zip.file("word/settings.xml", `<w:settings ${w}><w:defaultTabStop w:val="720"/></w:settings>`);
        zip.file("word/styles.xml", `<w:styles ${w}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Tabbed"><w:name w:val="Tabbed"/><w:basedOn w:val="Normal"/><w:pPr>${stylePPr}</w:pPr></w:style></w:styles>`);
        zip.file("word/document.xml", `<w:document ${w}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`);

        const div = document.createElement("div");
        document.body.appendChild(div);
        await docx.renderAsync(await zip.generateAsync({ type: "blob" }), div, null, { experimental: true });
        // tab stops are updated on a timer after render
        await new Promise(r => setTimeout(r, 700));
        return div;
    }

    // position of a text relative to the left page margin
    function locate(div, text) {
        const span = Array.from(div.querySelectorAll("p span")).find(s => s.textContent.startsWith(text));
        const range = document.createRange();
        range.selectNodeContents(span);
        const origin = div.querySelector("article").getBoundingClientRect().left;
        const rect = range.getClientRects()[0];
        return { left: rect.left - origin, right: rect.right - origin };
    }

    const styled = `<w:pStyle w:val="Tabbed"/>`;

    it("uses the stops of the paragraph style, also with a hanging indent", async () => {
        const div = await render(
            paragraph(styled, "TO:\tRecipient") +
            paragraph(styled, "SUBJECT:\tValue long enough to wrap onto a second line, which the hanging indent starts at 1.5 inches like the first line of it"),
            tabs(["left", 2160]) + `<w:ind w:left="2160" w:hanging="2160"/>`);

        expect(Math.abs(locate(div, "Recipient").left - 1.5 * inch)).toBeLessThan(1);
        expect(Math.abs(locate(div, "Value").left - 1.5 * inch)).toBeLessThan(1);
        div.remove();
    });

    it("places several tabs of one paragraph", async () => {
        const div = await render(paragraph(tabs(["left", 1440], ["left", 4320]), "One\tTwo\tThree"));

        expect(Math.abs(locate(div, "Two").left - inch)).toBeLessThan(1);
        expect(Math.abs(locate(div, "Three").left - 3 * inch)).toBeLessThan(1);
        div.remove();
    });

    it("reaches a right stop at the margin from an indented paragraph", async () => {
        const div = await render(paragraph(tabs(["right", 9360]) + `<w:ind w:left="2880"/>`, "Label\tEnd"));

        expect(Math.abs(locate(div, "End").right - 6.5 * inch)).toBeLessThan(1);
        div.remove();
    });

    it("uses a hanging indent as a stop", async () => {
        const div = await render(paragraph(`<w:ind w:left="1080" w:hanging="1080"/>`, "a)\tItem"));

        expect(Math.abs(locate(div, "Item").left - 0.75 * inch)).toBeLessThan(1);
        div.remove();
    });

    it("continues with multiples of the default size after the last stop", async () => {
        const div = await render(paragraph(tabs(["left", 1800]), "One\tI\tNext"));

        expect(Math.abs(locate(div, "Next").left - 1.5 * inch)).toBeLessThan(1);
        div.remove();
    });

    it("does not stretch table cells", async () => {
        const cell = `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${paragraph(styled, "Name\tDate")}</w:tc>`;
        const plain = `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${paragraph("", "Plain")}</w:tc>`;
        const div = await render(`<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${cell}${plain}</w:tr></w:tbl>` + paragraph("", "After"),
            tabs(["right", 8647]));
        const [a, b] = Array.from(div.querySelectorAll("td")).map(td => td.getBoundingClientRect().width);

        // cell paddings (2px per cell) come on top of the declared widths and don't fit the table,
        // the browser takes them from the columns depending on their content
        expect(Math.abs(a - b)).toBeLessThan(5);
        div.remove();
    });
});

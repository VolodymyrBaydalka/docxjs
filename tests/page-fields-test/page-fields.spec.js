describe("Page number fields", function () {
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const REL = "http://schemas.openxmlformats.org/package/2006/relationships";

    const pageBreak = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
    const text = (value) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;

    // a field the way Word writes it: begin, instruction, separate, cached result, end
    const complexField = (instr, cached, rPr = "") => `
        <w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>
        <w:r>${rPr}<w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>
        <w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>
        <w:r>${rPr}<w:t>${cached}</w:t></w:r>
        <w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;

    let container;

    beforeEach(() => {
        container = document.createElement("div");
        document.body.appendChild(container);
    });

    afterEach(() => container.remove());

    async function render({ body, footer, header, sectPr = "" }) {
        const zip = new JSZip();
        const parts = [["footer", footer], ["header", header]].filter(([, xml]) => xml != null);

        zip.file("[Content_Types].xml", `
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
                <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                ${parts.map(([name]) => `<Override PartName="/word/${name}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`).join("")}
            </Types>`);
        zip.file("_rels/.rels", `
            <Relationships xmlns="${REL}">
                <Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>
            </Relationships>`);
        zip.file("word/_rels/document.xml.rels", `
            <Relationships xmlns="${REL}">
                ${parts.map(([name]) => `<Relationship Id="${name}1" Type="${R}/${name}" Target="${name}1.xml"/>`).join("")}
            </Relationships>`);

        for (const [name, xml] of parts) {
            const tag = name == "footer" ? "ftr" : "hdr";
            zip.file(`word/${name}1.xml`, `<w:${tag} xmlns:w="${W}">${xml}</w:${tag}>`);
        }

        zip.file("word/document.xml", `
            <w:document xmlns:w="${W}" xmlns:r="${R}">
                <w:body>
                    ${body}
                    <w:sectPr>
                        ${parts.map(([name]) => `<w:${name}Reference w:type="default" r:id="${name}1"/>`).join("")}
                        <w:pgSz w:w="11906" w:h="16838"/>
                        ${sectPr}
                    </w:sectPr>
                </w:body>
            </w:document>`);

        await docx.renderAsync(await zip.generateAsync({ type: "blob" }), container);

        return Array.from(container.querySelectorAll("section.docx"));
    }

    const texts = (pages, selector) => pages.map(p => p.querySelector(selector).textContent.trim());
    const threePages = text("one") + pageBreak + text("two") + pageBreak + text("three");

    it("numbers a complex PAGE field of a footer per page, instead of its cached result", async () => {
        const pages = await render({
            body: threePages,
            footer: `<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>${complexField("PAGE", "9")}</w:p>`
        });

        expect(pages.length).toBe(3);
        expect(texts(pages, "footer")).toEqual(["Page 1", "Page 2", "Page 3"]);
    });

    it("keeps the formatting of the field's result run", async () => {
        const pages = await render({
            body: text("one"),
            footer: `<w:p>${complexField("PAGE \\* MERGEFORMAT", "9", "<w:rPr><w:b/></w:rPr>")}</w:p>`
        });

        const spans = Array.from(pages[0].querySelectorAll("footer span")).filter(s => s.textContent);

        expect(spans.length).toBe(1);
        expect(spans[0].textContent).toBe("1");
        expect(spans[0].style.fontWeight).toBe("bold");
    });

    it("draws the number once when the cached result is split over runs", async () => {
        const pages = await render({
            body: text("one") + pageBreak + text("two"),
            footer: `<w:p>
                <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:instrText>PAGE</w:instrText></w:r>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:t>1</w:t></w:r>
                <w:r><w:t>2</w:t></w:r>
                <w:r><w:fldChar w:fldCharType="end"/></w:r>
            </w:p>`
        });

        expect(texts(pages, "footer")).toEqual(["1", "2"]);
    });

    it("numbers a complex field that has no cached result (begin, instruction and end in one run)", async () => {
        const pages = await render({
            body: text("one") + pageBreak + text("two"),
            footer: `<w:p><w:r>
                <w:rPr><w:i/></w:rPr>
                <w:fldChar w:fldCharType="begin"/>
                <w:instrText>PAGE</w:instrText>
                <w:fldChar w:fldCharType="end"/>
            </w:r></w:p>`
        });

        expect(texts(pages, "footer")).toEqual(["1", "2"]);
        expect(pages[1].querySelector("footer span").style.fontStyle).toBe("italic");
    });

    it("numbers a simple PAGE field of a header", async () => {
        const pages = await render({
            body: text("one") + pageBreak + text("two"),
            header: `<w:p>
                <w:r><w:t xml:space="preserve">- </w:t></w:r>
                <w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:b/></w:rPr><w:t>9</w:t></w:r></w:fldSimple>
                <w:r><w:t xml:space="preserve"> -</w:t></w:r>
            </w:p>`
        });

        expect(texts(pages, "header")).toEqual(["- 1 -", "- 2 -"]);
        expect(Array.from(pages[1].querySelectorAll("header span")).find(s => s.textContent == "2").style.fontWeight).toBe("bold");
    });

    it("numbers a simple PAGE field that has no cached result", async () => {
        const pages = await render({
            body: text("one") + pageBreak + text("two"),
            footer: `<w:p><w:fldSimple w:instr="PAGE"/></w:p>`
        });

        expect(texts(pages, "footer")).toEqual(["1", "2"]);
    });

    it("counts the rendered pages for NUMPAGES", async () => {
        const pages = await render({
            body: threePages,
            footer: `<w:p>
                ${complexField("PAGE", "9")}
                <w:r><w:t xml:space="preserve"> / </w:t></w:r>
                <w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple>
            </w:p>`
        });

        expect(texts(pages, "footer")).toEqual(["1 / 3", "2 / 3", "3 / 3"]);
    });

    it("numbers a PAGE field of the body with the page it is on", async () => {
        const pages = await render({
            body: text("one") + pageBreak + `<w:p><w:r><w:t xml:space="preserve">This is page </w:t></w:r>${complexField("PAGE", "9")}</w:p>`
        });

        expect(pages[1].querySelector("article").textContent.trim()).toBe("This is page 2");
    });

    it("starts at the section's first page number and uses its number format", async () => {
        const pages = await render({
            body: threePages,
            footer: `<w:p>${complexField("PAGE", "9")}</w:p>`,
            sectPr: `<w:pgNumType w:fmt="lowerRoman" w:start="4"/>`
        });

        expect(texts(pages, "footer")).toEqual(["iv", "v", "vi"]);
    });

    it("restarts the numbering at a section that sets its first page number", async () => {
        const pages = await render({
            body: text("one") + pageBreak + `<w:p>
                    <w:pPr><w:sectPr><w:footerReference w:type="default" r:id="footer1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>
                    <w:r><w:t>two</w:t></w:r>
                </w:p>` + text("three") + pageBreak + text("four"),
            footer: `<w:p>${complexField("PAGE", "9")}</w:p>`,
            sectPr: `<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgNumType w:start="1"/>`
        });

        expect(texts(pages, "footer")).toEqual(["1", "2", "1", "2"]);
    });

    it("applies the number format of the field's own switch", async () => {
        const pages = await render({
            body: text("one") + pageBreak + text("two"),
            footer: `<w:p>
                ${complexField("PAGE \\* ROMAN", "9")}
                <w:r><w:t xml:space="preserve"> </w:t></w:r>
                ${complexField("PAGE \\* alphabetic \\* MERGEFORMAT", "9")}
            </w:p>`
        });

        expect(texts(pages, "footer")).toEqual(["I a", "II b"]);
    });

    it("leaves the cached result of other fields as it is", async () => {
        const pages = await render({
            body: text("one") + pageBreak + `<w:p>
                    ${complexField("DATE \\@ \"yyyy\"", "2024")}
                    <w:r><w:t xml:space="preserve"> see page </w:t></w:r>
                    ${complexField("PAGEREF _Toc1 \\h", "7")}
                    <w:r><w:t xml:space="preserve"> for </w:t></w:r>
                    <w:fldSimple w:instr=" MERGEFIELD Name "><w:r><w:t>«Name»</w:t></w:r></w:fldSimple>
                </w:p>`
        });

        expect(pages[1].querySelector("article").textContent.trim()).toBe("2024 see page 7 for «Name»");
    });

    it("leaves a PAGE field that is part of another field's instruction alone", async () => {
        const pages = await render({
            body: text("one") + pageBreak + `<w:p>
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="end"/></w:r>
                    <w:r><w:instrText xml:space="preserve"> = 1 "first" "later" </w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                    <w:r><w:t>later</w:t></w:r>
                    <w:r><w:fldChar w:fldCharType="end"/></w:r>
                </w:p>`
        });

        expect(pages[1].querySelector("article").textContent.trim()).toBe("later");
    });
});

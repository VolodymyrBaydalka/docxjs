describe("table text direction", function () {
    it("maps w:textDirection values to CSS writing modes", async () => {
        const docBlob = await fetch(`/base/tests/table-text-direction/document.docx`).then(r => r.blob());

        const div = document.createElement("div");
        document.body.appendChild(div);

        await docx.renderAsync(docBlob, div);

        const cells = div.querySelector("tr").querySelectorAll("td");

        expect(cells.length).toBe(3);

        // lrTb: Left to Right, Top to Bottom -> horizontal text
        expect(cells[0].style.writingMode).toBe("horizontal-tb");
        expect(cells[0].style.transform).toBe("none");

        // tbRl: Top to Bottom, Right to Left -> vertical text
        expect(cells[1].style.writingMode).toBe("vertical-rl");
        expect(cells[1].style.transform).toBe("none");

        // btLr: Bottom to Top, Left to Right -> vertical text rotated 180deg
        expect(cells[2].style.writingMode).toBe("vertical-rl");
        expect(cells[2].style.transform).toBe("rotate(180deg)");

        div.remove();
    });
});

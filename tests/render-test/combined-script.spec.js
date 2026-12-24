describe("Render combined subscript and superscript", function () {
  const mathNS = "http://www.w3.org/1998/Math/MathML";
  const run = text => `<m:r><m:t>${text}</m:t></m:r>`;
  let container;

  beforeEach(() => {
    container = document.createElement("div");
    document.body.appendChild(container);
  });

  afterEach(() => container.remove());

  // Build a minimal DOCX rather than relying on Word-generated fixtures.
  async function renderEquation(equation) {
    const zip = new JSZip();
    zip.file("[Content_Types].xml", `
      <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      </Types>`);
    zip.file("_rels/.rels", `
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>`);
    zip.file("word/document.xml", `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <w:body>
          <w:p><w:r><w:t>Before </w:t></w:r><m:oMath>${equation}</m:oMath><w:r><w:t> after</w:t></w:r></w:p>
          <w:sectPr/>
        </w:body>
      </w:document>`);

    await docx.renderAsync(await zip.generateAsync({ type: "blob" }), container);
    return container.querySelector("math");
  }

  function assertScript(math, tagName, expectedArguments) {
    const script = math.firstElementChild;
    expect(script).not.toBeNull();
    if (!script) return;

    expect(script.namespaceURI).toBe(mathNS);
    expect(script.localName).toBe(tagName);
    expect(Array.from(script.children, child => child.namespaceURI))
      .toEqual(expectedArguments.map(() => mathNS));
    expect(Array.from(script.children, child => child.textContent))
      .toEqual(expectedArguments);
  }

  it("renders base, subscript and superscript in MathML argument order", async () => {
    const math = await renderEquation(`
      <m:sSubSup><m:sSubSupPr/>
        <m:e>${run("x")}</m:e><m:sub>${run("i")}</m:sub><m:sup>${run("2")}</m:sup>
      </m:sSubSup>`);
    assertScript(math, "msubsup", ["x", "i", "2"]);
    expect(container.querySelector("p").textContent).toBe("Before xi2 after");
  });

  it("keeps multi-run arguments grouped in the same three script slots", async () => {
    const math = await renderEquation(`
      <m:sSubSup>
        <m:e>${run("a")}${run("b")}</m:e>
        <m:sub>${run("i")}${run("+")}${run("1")}</m:sub>
        <m:sup>${run("n")}${run("+")}${run("2")}</m:sup>
      </m:sSubSup>`);
    assertScript(math, "msubsup", ["ab", "i+1", "n+2"]);
  });

  it("continues to render a standalone subscript", async () => {
    const math = await renderEquation(`<m:sSub><m:e>${run("x")}</m:e><m:sub>${run("i")}</m:sub></m:sSub>`);
    assertScript(math, "msub", ["x", "i"]);
  });

  it("continues to render a standalone superscript", async () => {
    const math = await renderEquation(`<m:sSup><m:e>${run("x")}</m:e><m:sup>${run("2")}</m:sup></m:sSup>`);
    assertScript(math, "msup", ["x", "2"]);
  });
});

const assert = require("assert");
const fs = require("fs");
const path = require("path");
const yauzl = require("yauzl");
const carbone = require("../lib/index");
const file = require("../lib/file");
const params = require("../lib/params");
const input = require("../lib/input");
const string = require("../formatters/string");
const { DROP_SLIDE } = require("../lib/postprocessor");

const zip = (files) =>
  new Promise((resolve, reject) =>
    file.zip(
      Object.entries(files).map(([name, data]) => ({ name, data: Buffer.from(data) })),
      (err, buf) => (err ? reject(err) : resolve(buf))
    )
  );
const unzip = (buf) =>
  new Promise((resolve, reject) =>
    file.unzip(buf, (err, files) =>
      err ? reject(err) : resolve(Object.fromEntries(files.map((f) => [f.name, f.data.toString()])))
    )
  );
const render = (template, data, options = {}) =>
  new Promise((resolve, reject) =>
    carbone.render(template, data, options, (err, res) => (err ? reject(err) : resolve(res)))
  );
const renderXML = (xml, data, options = {}) =>
  new Promise((resolve, reject) =>
    carbone.renderXML(xml, data, options, (err, res) => (err ? reject(err) : resolve(res)))
  );
async function renderZip(ext, files, data) {
  const template = path.join(params.tempPath, `ft_${process.pid}_${Math.random()}.${ext}`);
  fs.writeFileSync(template, await zip(files));
  try {
    return await unzip(await render(template, data, { extension: ext }));
  } finally {
    fs.unlinkSync(template);
  }
}

describe("Freshtracks fork", function () {
  describe("slides", function () {
    const page = (n, body) => `<draw:page draw:name="${n}"><text:p>${body}</text:p></draw:page>`;
    const odp = (marker) => ({
      "content.xml": `<office:presentation>${page("a", "first")}${page("b", marker)}${page("c", "last")}</office:presentation>`,
      "META-INF/manifest.xml": "<manifest:manifest></manifest:manifest>",
    });
    const names = (xml) => [...xml.matchAll(/draw:name="(\w)"/g)].map((m) => m[1]).join("");

    it("drop(slide) removes only that slide, when the condition is true", async function () {
      for (const marker of ["{d.n:ifEM:drop(slide)}", "{d.n:drop(slide)}"]) {
        for (const [n, expected] of [["", "ac"], [null, "ac"], ["text", "abc"]]) {
          const xml = (await renderZip("odp", odp(marker), { n }))["content.xml"];
          assert.strictEqual(names(xml), expected, `${marker} ${n}`);
          assert.ok(!xml.includes(DROP_SLIDE));
          if (n) assert.ok(xml.includes("text"));
        }
      }
    });
    it("convCRLF breaks lines in ODP", async function () {
      const xml = (await renderZip("odp", odp("{d.n:convCRLF}"), { n: "a\nb" }))["content.xml"];
      assert.ok(xml.includes("a<text:line-break/>b"));
    });
  });

  describe("html formatter", function () {
    const html = (s) => Buffer.from(string.html(s).slice(5, -5), "base64").toString();
    it("keeps &, < and > escaped in Word", async function () {
      const files = {
        "word/document.xml": "<w:document><w:body><w:p><w:r><w:t>{d.h:html}</w:t></w:r></w:p></w:body></w:document>",
        "word/styles.xml": "<w:styles></w:styles>",
        "word/_rels/document.xml.rels": "<Relationships></Relationships>",
        "[Content_Types].xml": "<Types></Types>",
      };
      const out = await renderZip("docx", files, { h: "<p>R&amp;D, 5 &lt; 6 &gt; 4, [x] \\ &eacute;</p>" });
      const xml = out["word/document.xml"];
      assert.ok(xml.includes("R&amp;D, 5 &lt; 6 &gt; 4, [x] \\ é"), xml);
    });
    it("collapses white space without joining words", function () {
      assert.strictEqual(html("<p>a\n  b <b>c</b> d</p>\n\n<p> e </p>"), "<p>a b <b>c</b> d</p><p>e</p>");
    });
  });

  describe("security", function () {
    it("refuses an extension that is not a file format", function () {
      for (const e of ["../x", "a/b", "docx\0", "toolongext", {}, ["docx"]]) {
        assert.strictEqual(input.parseExtension(e), null);
      }
      assert.strictEqual(input.parseExtension(" DOCX "), "docx");
      assert.strictEqual(input.parseExtension(undefined), "");
    });
    it("refuses a template that expands too much", async function () {
      const buf = await zip({ a: "x".repeat(5000), b: "x".repeat(5000) });
      const max = params.maxTemplateUncompressedSize;
      params.maxTemplateUncompressedSize = 6000;
      try {
        await assert.rejects(unzip(buf), /too large/);
      } finally {
        params.maxTemplateUncompressedSize = max;
      }
      assert.strictEqual((await unzip(buf)).b.length, 5000);
    });
    it("limits decimals and padding", async function () {
      await assert.rejects(renderXML("<a>{d.n:formatN(41)}</a>", { n: 1 }));
      await assert.rejects(renderXML("<a>{d.n:padl(10001)}</a>", { n: "1" }));
      await assert.rejects(renderXML("<a>{d.n:padr(10001)}</a>", { n: "1" }));
    });
  });

  it("gets the time right around clock changes", async function () {
    const timezone = "America/Toronto";
    for (const [utc, local] of [
      ["2026-03-08T06:30:00Z", "01:30"],
      ["2026-03-08T07:30:00Z", "03:30"],
      ["2026-11-01T05:30:00Z", "01:30"],
      ["2026-11-01T06:30:00Z", "01:30"],
      ["2026-07-01T12:00:00Z", "08:00"],
    ]) {
      const xml = await renderXML("<a>{d.t:formatD(HH:mm)}</a>", { t: utc }, { timezone });
      assert.strictEqual(xml, `<a>${local}</a>`, utc);
    }
  });

  it("puts images inside HTML reports and leaves other reports' files alone", async function () {
    this.timeout(60000);
    const other = path.join(params.renderPath, "someone_else_html_1.png");
    fs.writeFileSync(other, "x");
    const images = () => fs.readdirSync(params.renderPath).filter((f) => f.includes("_html_"));
    const before = images();
    try {
      const template = path.join(__dirname, "datasets", "test_sample.docx");
      const html = (await render(template, {}, { convertTo: "html" })).toString();
      assert.ok(/<img[^>]+src="data:image\/\w+;base64,/.test(html), html.slice(0, 2000));
      assert.ok(fs.existsSync(other));
      assert.deepStrictEqual(images(), before);
    } finally {
      fs.unlinkSync(other);
    }
  });
});

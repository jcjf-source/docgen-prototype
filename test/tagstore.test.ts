import assert from "node:assert/strict";
import { test } from "node:test";
import { deflateSync } from "node:zlib";

import { maskedSummary } from "../src/check.ts";
import { checkTemplate } from "../src/index.ts";
import { escape, lines, NAMESPACES, render, template, type Block } from "./helpers.ts";

const XML = "<shop><o><n>1</n><kind>a</kind></o><o><n>2</n><kind>b</kind></o></shop>";
const LOOP = "<wr:forEach select='/shop/o[(kind = &apos;a&apos;) or (kind = &apos;secret&apos;)]' var='o'>";
const IF = "<wr:if select='/shop/o[(kind = &apos;a&apos;) and (n = &apos;1&apos;)]'>";
const START = (tag: string): string => tag.slice(0, 40) + "...";

const control = (tag: string, title: string, shown: string): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="${escape(title)}"/><w:tag w:val="${escape(tag)}"/><w:id w:val="77"/></w:sdtPr><w:sdtContent><w:r><w:t>${escape(shown)}</w:t></w:r></w:sdtContent></w:sdt>`;
const text = (value: string): string => `<w:r><w:t>${escape(value)}</w:t></w:r>`;
const line = (...inside: string[]): Block => ({ xml: `<w:p>${inside.join("")}</w:p>` });

function withList(blocks: Block[], xml: string, split = 0): Uint8Array {
  const packed = `<14.0.0.1:${xml.length}>${deflateSync(xml).toString("base64")}`;
  const pieces = split ? [packed.slice(0, split), packed.slice(split)] : [packed];
  const variables = pieces.map((p, i) => `<w:docVar w:name="WR_TAGS${i}" w:val="${escape(p)}"/>`).join("");
  return template(blocks, { parts: [{
    id: "rId50", type: "settings", name: "settings.xml", contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
    data: `<w:settings ${NAMESPACES}><w:docVars>${variables}</w:docVars></w:settings>`,
  }] });
}

const BODY = (loop: string, condition: string): Block[] => [line(loop, text("<wr:out select='${o.n}'/>"), text("</wr:forEach>"), condition, text("yes"), text("</wr:if>"))];

test("a tag that is shortened in the document is taken from Windward's list", async () => {
  const lists = [
    `<tags version="9.0"><tag id="k1">${escape(LOOP)}</tag><tag id="k2">${escape(IF)}</tag></tags>`,
    `<tags version="9.0"><tag key="k1" value="${escape(LOOP)}"/><tag key="k2" value="${escape(IF)}"/></tags>`,
    `<tags version="9.0"><tag><id>k1</id><text>${escape(LOOP)}</text></tag><tag><id>k2</id><text>${escape(IF)}</text></tag></tags>`,
  ];
  const bodies = [
    BODY(control("k1", "Loop", "[Loop]"), control("k2", START(IF), "[If]")),
    BODY(control("other", START(LOOP), START(LOOP)), control("", START(IF), "[If]")),
    BODY(text(START(LOOP)), text(START(IF))),
  ];
  for (const list of lists) {
    for (const [i, body] of bodies.entries()) {
      const t = withList(body, list, i === 1 ? 60 : 0);
      assert.deepEqual((await checkTemplate(t)).problems, [], `${list} ${i}`);
      assert.deepEqual(lines(await render(t, { xml: XML })), ["1yes"]);
    }
  }
});

test("a shortened tag without a clear match is reported with where it is", async () => {
  const twice = `<tags><tag id="a">${escape(LOOP)}</tag><tag id="b">${escape(LOOP.replace("secret", "hidden"))}</tag></tags>`;
  const checked = await checkTemplate(withList(BODY(control("x", START(LOOP), "[Loop]"), text("<wr:if select='/shop'>")), twice));
  const messages = checked.problems.map((p) => p.message);
  assert.match(messages[0]!, /can't be read.*\n {4}found in: 1 x document.xml w:p\/w:sdt\/w:sdtPr\/w:alias@w:val, control with alias:43 tag:1 id:2; list of tags: 2 tags, tags\[\], tags\/tag\[id:1\]\(\d+/);
  assert.match(messages[1]!, /doesn't match|no closing tag/);
  assert.doesNotMatch(maskedSummary([checked]), /secret|hidden|shop|kind/);
  assert.match(maskedSummary([checked]), /found in: 1 x document.xml/);
});

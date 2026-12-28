// mini-dom.js — tyle DOMParser, ile potrzebują czytniki XML aplikacji w testach bez przeglądarki (elementy, atrybuty, tekst).
const un = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
class El {
  constructor(name, attrs) { this.tagName = name; this.localName = name.replace(/^.*:/, ""); this.attrs = attrs; this.children = []; this.text = ""; }
  get textContent() { return un(this.text) + this.children.map((x) => x.textContent).join(""); }
  hasAttribute(n) { return n in this.attrs; }
  getAttribute(n) { return n in this.attrs ? this.attrs[n] : null; }
  getAttributeNS(_, n) { const k = Object.keys(this.attrs).find((a) => a.endsWith(`:${n}`)); return k ? this.attrs[k] : null; }
  getElementsByTagNameNS(_, n) { return this.children.flatMap((x) => [...(x.localName === n ? [x] : []), ...x.getElementsByTagNameNS(_, n)]); }
  getElementsByTagName(n) { return this.children.flatMap((x) => [...(x.tagName === n ? [x] : []), ...x.getElementsByTagName(n)]); }
}
class DOMParser {
  parseFromString(xml) {
    const top = new El("#", {}), stack = [top];
    for (const m of xml.matchAll(/<\/([\w:]+)>|<([\w:]+)((?:\s+[\w:]+=(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g)) {
      const parent = stack[stack.length - 1];
      if (m[1]) stack.pop();
      else if (m[2]) {
        const e = new El(m[2], Object.fromEntries([...m[3].matchAll(/([\w:]+)=(?:"([^"]*)"|'([^']*)')/g)].map((a) => [a[1], un(a[2] ?? a[3])])));
        parent.children.push(e);
        if (!m[4]) stack.push(e);
      } else parent.text += m[5];
    }
    return top;
  }
}
module.exports = { DOMParser };

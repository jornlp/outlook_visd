const formatting = new Set([
  "A", "B", "BR", "DIV", "EM", "FONT", "I", "P", "S", "SMALL", "SPAN", "STRONG",
  "SUB", "SUP", "TABLE", "TBODY", "TD", "TR", "U",
]);
const styles = [
  "color", "background-color", "font-family", "font-size", "font-style", "font-weight",
  "line-height", "padding", "text-align", "text-decoration", "vertical-align",
];

export function cleanSignatureHtml(html) {
  const pasted = document.createElement("template");
  pasted.innerHTML = html;
  const output = document.createElement("div");

  function append(source, target) {
    for (const node of source.childNodes) {
      if (node.nodeType === Node.TEXT_NODE) {
        target.append(document.createTextNode(node.textContent));
        continue;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) continue;
      if (["SCRIPT", "STYLE", "IFRAME", "OBJECT", "SVG", "MATH"].includes(node.tagName)) continue;
      if (node.tagName === "IMG") {
        const src = node.getAttribute("src") || "";
        if (/^https:\/\//i.test(src)) {
          const image = document.createElement("img");
          image.src = src;
          image.alt = node.getAttribute("alt") || "";
          for (const axis of ["width", "height"]) {
            const size = Number(node.getAttribute(axis));
            if (size > 0 && size <= 1000) image[axis] = size;
          }
          target.append(image);
        }
        continue;
      }
      if (!formatting.has(node.tagName)) {
        append(node, target);
        continue;
      }
      const element = document.createElement(node.tagName);
      if (node.tagName === "A") {
        const href = node.getAttribute("href") || "";
        if (/^(https?:\/\/|mailto:|tel:)/i.test(href)) element.href = href;
      }
      if (node.tagName === "FONT") {
        for (const attribute of ["face", "color", "size"]) {
          if (node.hasAttribute(attribute)) element.setAttribute(attribute, node.getAttribute(attribute));
        }
      }
      for (const property of styles) {
        const value = node.style?.getPropertyValue(property);
        if (value) element.style.setProperty(property, value);
      }
      append(node, element);
      target.append(element);
    }
  }

  append(pasted.content, output);
  return output.innerHTML;
}

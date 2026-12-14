// 零依赖的 XML 良构性校验器。
//
// 为什么需要它：macOS 上用 /usr/bin/xmllint 校验 WPS 的 publish.xml，Windows 没有这个工具。
// 调用 PowerShell 的 [xml] 会处理 DTD（有 XXE 风险），要正确禁用得自己搭 XmlReaderSettings，
// 还要跨进程传编码；为一个两行的配置文件不值得。
//
// 覆盖：标签配对、属性语法（引号/等号/重名）、注释 / CDATA / 处理指令、
//       预定义实体与数字字符引用、唯一根元素、根元素外只允许空白。
// 不覆盖：命名空间 URI 的合法性、XML 1.1 特性、外部实体（已整体拒绝 DTD）。
//
// 安全性质：任何 <!DOCTYPE / <!ENTITY 声明一律判为无效（与 macOS 上的 xmllint --nonet 一致）。

// XML 1.0 Fifth Edition NameStartChar / NameChar (code point ranges).
const NAME_START = ':A-Z_a-z\\u00C0-\\u00D6\\u00D8-\\u00F6\\u00F8-\\u02FF\\u0370-\\u037D\\u037F-\\u1FFF\\u200C-\\u200D\\u2070-\\u218F\\u2C00-\\u2FEF\\u3001-\\uD7FF\\uF900-\\uFDCF\\uFDF0-\\uFFFD\\u{10000}-\\u{EFFFF}';
const NAME_RE = new RegExp(`^[${NAME_START}][${NAME_START}\\-.0-9\\u00B7\\u0300-\\u036F\\u203F-\\u2040]*$`, 'u');
const XML_CHARS_RE = /^[\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]*$/u;
const XML_DECL_RE = /^<\?xml[\t\n\r ]+version[\t\n\r ]*=[\t\n\r ]*(['"])1\.0\1(?:[\t\n\r ]+encoding[\t\n\r ]*=[\t\n\r ]*(['"])[A-Za-z][A-Za-z0-9._-]*\2)?(?:[\t\n\r ]+standalone[\t\n\r ]*=[\t\n\r ]*(['"])(?:yes|no)\3)?[\t\n\r ]*\?>/;
const PREDEFINED_ENTITIES = new Set(['amp', 'lt', 'gt', 'quot', 'apos']);
const WHITESPACE = new Set([' ', '\t', '\n', '\r']);

/** 校验文本或属性值里的实体引用：只允许 5 个预定义实体和数字字符引用。 */
function entitiesAreValid(text) {
  let index = 0;
  for (;;) {
    const amp = text.indexOf('&', index);
    if (amp === -1) return true;
    const semi = text.indexOf(';', amp);
    if (semi === -1) return false;
    const name = text.slice(amp + 1, semi);
    if (name.startsWith('#')) {
      const hex = /^#x([0-9A-Fa-f]+)$/.exec(name);
      const dec = /^#([0-9]+)$/.exec(name);
      if (!hex && !dec) return false;
      const code = hex ? Number.parseInt(hex[1], 16) : Number.parseInt(dec[1], 10);
      if (!Number.isInteger(code) || code > 0x10FFFF || !XML_CHARS_RE.test(String.fromCodePoint(code))) return false;
    } else if (!PREDEFINED_ENTITIES.has(name)) {
      return false;
    }
    index = semi + 1;
  }
}

/** 元素内容：不允许出现 "]]>"，实体引用必须合法。根元素之外只允许空白。 */
function contentIsValid(text, insideRoot) {
  if (!insideRoot) return /^[ \t\n\r]*$/.test(text);
  if (text.includes(']]>')) return false;
  return entitiesAreValid(text);
}

/**
 * 解析一个开始标签。
 * @returns {{ name: string, selfClosing: boolean, end: number } | null} end 是 '>' 之后的下标
 */
function parseStartTag(source, start) {
  let i = start + 1;
  const nameStart = i;
  while (i < source.length && !WHITESPACE.has(source[i]) && source[i] !== '>' && source[i] !== '/') i += 1;
  const name = source.slice(nameStart, i);
  if (!NAME_RE.test(name)) return null;
  const attributes = new Set();
  for (;;) {
    const whitespaceStart = i;
    while (i < source.length && WHITESPACE.has(source[i])) i += 1;
    if (i >= source.length) return null;
    const char = source[i];
    if (char === '>') return { name, selfClosing: false, end: i + 1 };
    if (char === '/') {
      if (source[i + 1] !== '>') return null;
      return { name, selfClosing: true, end: i + 2 };
    }
    // 每个属性前都必须有 XML 空白（包括前一个属性之后）。
    if (i === whitespaceStart) return null;
    // 属性名
    const attrStart = i;
    while (i < source.length && !WHITESPACE.has(source[i]) && source[i] !== '=' && source[i] !== '>' && source[i] !== '/') i += 1;
    const attrName = source.slice(attrStart, i);
    if (!NAME_RE.test(attrName)) return null;
    if (attributes.has(attrName)) return null;
    attributes.add(attrName);
    while (i < source.length && WHITESPACE.has(source[i])) i += 1;
    if (source[i] !== '=') return null;
    i += 1;
    while (i < source.length && WHITESPACE.has(source[i])) i += 1;
    const quote = source[i];
    if (quote !== '"' && quote !== "'") return null;
    i += 1;
    const valueStart = i;
    while (i < source.length && source[i] !== quote) i += 1;
    if (i >= source.length) return null;
    const value = source.slice(valueStart, i);
    if (value.includes('<')) return null;
    if (!entitiesAreValid(value)) return null;
    i += 1;
  }
}

/** 解析一个结束标签，返回 { name, end } 或 null。 */
function parseEndTag(source, start) {
  let i = start + 2;
  const nameStart = i;
  while (i < source.length && !WHITESPACE.has(source[i]) && source[i] !== '>') i += 1;
  const name = source.slice(nameStart, i);
  if (!NAME_RE.test(name)) return null;
  while (i < source.length && WHITESPACE.has(source[i])) i += 1;
  if (source[i] !== '>') return null;
  return { name, end: i + 1 };
}

/** 判断一段文本是否是良构的 XML（不含 DTD / 实体声明）。 */
export function isWellFormedXml(text) {
  const source = String(text ?? '');
  if (!source || !XML_CHARS_RE.test(source)) return false;

  const stack = [];
  let rootCount = 0;
  let i = source.startsWith('\uFEFF') ? 1 : 0;
  if (source.startsWith('<?xml', i) && WHITESPACE.has(source[i + 5])) {
    const declaration = XML_DECL_RE.exec(source.slice(i));
    if (!declaration) return false;
    i += declaration[0].length;
  }
  while (i < source.length) {
    const lt = source.indexOf('<', i);
    if (lt === -1) {
      if (!contentIsValid(source.slice(i), stack.length > 0)) return false;
      i = source.length;
      break;
    }
    if (lt > i && !contentIsValid(source.slice(i, lt), stack.length > 0)) return false;

    if (source.startsWith('<!--', lt)) {
      const end = source.indexOf('-->', lt + 4);
      if (end === -1 || source.slice(lt + 4, end).includes('--') || (end > lt + 4 && source[end - 1] === '-')) return false;
      i = end + 3;
      continue;
    }
    if (source.startsWith('<![CDATA[', lt)) {
      const end = source.indexOf(']]>', lt + 9);
      if (end === -1) return false;
      if (stack.length === 0) return false;
      i = end + 3;
      continue;
    }
    if (source.startsWith('<?', lt)) {
      const end = source.indexOf('?>', lt + 2);
      if (end === -1) return false;
      const body = source.slice(lt + 2, end);
      const separator = body.search(/[ \t\r\n]/);
      const target = separator === -1 ? body : body.slice(0, separator);
      if (!NAME_RE.test(target) || target.toLowerCase() === 'xml') return false;
      i = end + 2;
      continue;
    }
    // DTD、实体声明及其他标记声明均不允许。
    if (source.startsWith('<!', lt)) return false;
    if (source.startsWith('</', lt)) {
      const tag = parseEndTag(source, lt);
      if (!tag) return false;
      if (stack.length === 0 || stack[stack.length - 1] !== tag.name) return false;
      stack.pop();
      i = tag.end;
      continue;
    }
    const tag = parseStartTag(source, lt);
    if (!tag) return false;
    if (stack.length === 0) {
      rootCount += 1;
      if (rootCount > 1) return false;
    }
    if (!tag.selfClosing) stack.push(tag.name);
    i = tag.end;
  }
  return stack.length === 0 && rootCount === 1;
}

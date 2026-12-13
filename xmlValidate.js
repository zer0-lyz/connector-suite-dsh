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

const NAME_RE = /^[A-Za-z_:][A-Za-z0-9_.:-]*$/;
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
      if (!Number.isInteger(code) || code <= 0 || code > 0x10FFFF) return false;
      if (code >= 0xD800 && code <= 0xDFFF) return false;
    } else if (!PREDEFINED_ENTITIES.has(name)) {
      return false;
    }
    index = semi + 1;
  }
}

/** 元素内容：不允许出现 "]]>"，实体引用必须合法。根元素之外只允许空白。 */
function contentIsValid(text, insideRoot) {
  if (!insideRoot) return /^\s*$/.test(text);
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
    while (i < source.length && WHITESPACE.has(source[i])) i += 1;
    if (i >= source.length) return null;
    const char = source[i];
    if (char === '>') return { name, selfClosing: false, end: i + 1 };
    if (char === '/') {
      if (source[i + 1] !== '>') return null;
      return { name, selfClosing: true, end: i + 2 };
    }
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
  if (!source) return false;
  // DTD 与实体声明一律拒绝：读取外部资源、实体展开都不该出现在这个配置文件里。
  if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(source)) return false;

  const stack = [];
  let rootCount = 0;
  let i = 0;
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
      if (end === -1) return false;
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
      i = end + 2;
      continue;
    }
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

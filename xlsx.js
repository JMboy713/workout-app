// 외부 라이브러리 없이 .xlsx를 읽고, 시트 안의 수식을 다시 계산하는 모듈.

async function unzip(buffer) {
  const view = new DataView(buffer);
  let end = buffer.byteLength - 22;
  while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0) throw new Error('엑셀(.xlsx) 파일이 아닙니다.');

  const entries = new Map();
  const count = view.getUint16(end + 10, true);
  let p = view.getUint32(end + 16, true);
  for (let i = 0; i < count; i++) {
    const nameLen = view.getUint16(p + 28, true);
    const name = new TextDecoder().decode(new Uint8Array(buffer, p + 46, nameLen));
    entries.set(name, {
      method: view.getUint16(p + 10, true),
      size: view.getUint32(p + 20, true),
      offset: view.getUint32(p + 42, true),
    });
    p += 46 + nameLen + view.getUint16(p + 30, true) + view.getUint16(p + 32, true);
  }

  return async function readXml(name) {
    const e = entries.get(name);
    if (!e) return null;
    const start = e.offset + 30 + view.getUint16(e.offset + 26, true) + view.getUint16(e.offset + 28, true);
    let body = new Blob([new Uint8Array(buffer, start, e.size)]);
    if (e.method === 8) {
      body = await new Response(body.stream().pipeThrough(new DecompressionStream('deflate-raw'))).blob();
    }
    return new DOMParser().parseFromString(await body.text(), 'application/xml');
  };
}

const tags = (node, name) => [...node.getElementsByTagNameNS('*', name)];

function resolve(from, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  for (const s of target.split('/')) s === '..' ? parts.pop() : parts.push(s);
  return parts.join('/');
}

async function relations(readXml, path) {
  const doc = await readXml(path.replace(/([^/]+)$/, '_rels/$1.rels'));
  return doc ? tags(doc, 'Relationship').map((r) => ({
    id: r.getAttribute('Id'),
    type: r.getAttribute('Type').split('/').pop(),
    path: resolve(path, r.getAttribute('Target')),
  })) : [];
}

// 도형 안의 글. 단락과 줄바꿈을 유지한다.
function drawingTexts(doc) {
  return tags(doc, 'txBody').map((body) =>
    tags(body, 'p').map((para) =>
      [...para.getElementsByTagNameNS('*', '*')]
        .map((n) => (n.localName === 't' ? n.textContent : n.localName === 'br' ? '\n' : ''))
        .join('')
    ).join('\n').trim()
  ).filter(Boolean);
}

const toNumber = (col) => [...col].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
function toLetters(n) {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

// 공유 수식: 원본 칸의 수식에서 $가 없는 참조를 떨어진 거리만큼 옮긴다.
function shiftFormula(formula, from, to) {
  const [, c1, r1] = from.match(/([A-Z]+)(\d+)/);
  const [, c2, r2] = to.match(/([A-Z]+)(\d+)/);
  return formula.replace(/'[^']*'!?|(\$?)\b([A-Z]{1,3})(\$?)(\d+)\b/g, (all, fixCol, col, fixRow, row) => {
    if (!col) return all;
    const newCol = fixCol ? col : toLetters(toNumber(col) + toNumber(c2) - toNumber(c1));
    return fixCol + newCol + fixRow + (fixRow ? row : +row + +r2 - +r1);
  });
}

// 결과: { 시트이름: { cells: { A1: {v, f?, fmt?} }, texts: [도형 글] } }
export async function readWorkbook(buffer) {
  const readXml = await unzip(buffer);
  const wbPath = 'xl/workbook.xml';
  const wb = await readXml(wbPath);
  if (!wb) throw new Error('엑셀(.xlsx) 파일이 아닙니다.');

  const stringsDoc = await readXml('xl/sharedStrings.xml');
  const strings = stringsDoc
    ? tags(stringsDoc, 'si').map((si) => tags(si, 't').map((t) => t.textContent).join(''))
    : [];

  const styles = await readXml('xl/styles.xml');
  const formats = new Map(tags(styles, 'numFmt').map((n) => [n.getAttribute('numFmtId'), n.getAttribute('formatCode')]));
  const cellFormats = [...tags(styles, 'cellXfs')[0].children].map((xf) => formats.get(xf.getAttribute('numFmtId')));

  const rels = await relations(readXml, wbPath);
  const book = {};
  for (const sheet of tags(wb, 'sheet')) {
    const rid = [...sheet.attributes].find((a) => a.localName === 'id').value;
    const path = rels.find((r) => r.id === rid).path;
    const doc = await readXml(path);
    const cells = {};
    const shared = new Map();
    for (const c of tags(doc, 'c')) {
      const ref = c.getAttribute('r');
      const fNode = tags(c, 'f')[0];
      let f = fNode?.textContent;
      if (fNode?.getAttribute('t') === 'shared') {
        const si = fNode.getAttribute('si');
        if (f) shared.set(si, { f, ref });
        else f = shiftFormula(shared.get(si).f, shared.get(si).ref, ref);
      }
      const raw = tags(c, 'v')[0]?.textContent;
      const type = c.getAttribute('t');
      let v = raw;
      if (type === 's') v = strings[+raw];
      else if (type === 'inlineStr') v = tags(c, 't').map((t) => t.textContent).join('');
      else if (raw !== undefined && type !== 'str') v = +raw;
      if (v === undefined && !f) continue;
      const cell = { v };
      if (f) cell.f = f;
      const fmt = cellFormats[+c.getAttribute('s')];
      if (fmt) cell.fmt = fmt;
      cells[ref] = cell;
    }
    const drawing = (await relations(readXml, path)).find((r) => r.type === 'drawing');
    const drawingDoc = drawing && await readXml(drawing.path);
    book[sheet.getAttribute('name')] = { cells, texts: drawingDoc ? drawingTexts(drawingDoc) : [] };
  }
  return book;
}

const FUNCTIONS = {
  // 0.55 * 100 = 55.00000000000001 같은 부동소수 오차로 한 단계 내려가지 않게 보정
  FLOOR: (x, step) => Math.floor(x / step + 1e-9) * step,
  ROUNDDOWN: (x, digits) => Math.trunc(x * 10 ** digits + 1e-9) / 10 ** digits,
};

const TOKEN = /\s*(?:(\d+\.?\d*)|(?:(?:'([^']+)'|([^\s'!+\-*/(),]+))!)?(\$?[A-Z]{1,3}\$?\d+)|([A-Z]+)(?=\()|([-+*/(),]))/y;

// overrides: { "시트!A1": 숫자 } — 입력 칸의 값을 대신한다.
export function createCalculator(book, overrides = {}) {
  const cache = new Map();

  function cellValue(sheet, ref) {
    const key = `${sheet}!${ref}`;
    if (key in overrides) return overrides[key];
    if (!cache.has(key)) {
      const cell = book[sheet]?.cells[ref];
      cache.set(key, cell?.f ? evaluate(cell.f, sheet) : cell?.v ?? 0);
    }
    return cache.get(key);
  }

  function evaluate(formula, sheet) {
    const tokens = [];
    const text = formula.trim();
    // cellValue가 evaluate를 다시 부르므로 읽던 위치는 지역 변수로 둔다.
    let at = 0;
    while (at < text.length) {
      TOKEN.lastIndex = at;
      const m = TOKEN.exec(text);
      if (!m) throw new Error(`지원하지 않는 수식: ${formula}`);
      at = TOKEN.lastIndex;
      if (m[1]) tokens.push({ num: +m[1] });
      else if (m[4]) tokens.push({ num: cellValue(m[2] ?? m[3] ?? sheet, m[4].replaceAll('$', '')) });
      else if (m[5]) tokens.push({ fn: m[5] });
      else tokens.push({ op: m[6] });
    }

    let i = 0;
    const isOp = (...ops) => ops.includes(tokens[i]?.op);
    const expect = (op) => {
      if (!isOp(op)) throw new Error(`잘못된 수식: ${formula}`);
      i++;
    };
    function sum() {
      let x = product();
      while (isOp('+', '-')) x = tokens[i++].op === '+' ? x + product() : x - product();
      return x;
    }
    function product() {
      let x = unary();
      while (isOp('*', '/')) x = tokens[i++].op === '*' ? x * unary() : x / unary();
      return x;
    }
    function unary() {
      if (isOp('-')) { i++; return -unary(); }
      const t = tokens[i++];
      if (t?.num !== undefined) return t.num;
      if (t?.op === '(') { const x = sum(); expect(')'); return x; }
      if (t?.fn && FUNCTIONS[t.fn]) {
        expect('(');
        const args = [sum()];
        while (isOp(',')) { i++; args.push(sum()); }
        expect(')');
        return FUNCTIONS[t.fn](...args);
      }
      throw new Error(`지원하지 않는 수식: ${formula}`);
    }
    const result = sum();
    if (i !== tokens.length) throw new Error(`잘못된 수식: ${formula}`);
    return result;
  }

  return cellValue;
}

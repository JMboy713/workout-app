// 엑셀 시트를 "주차 → 요일 → 운동 → 세트" 구조로 바꾼다.

export const RM_SHEET = '1RM입력';
export const LIFTS = [
  { id: 'squat', name: '스쿼트', cell: 'D16' },
  { id: 'bench', name: '벤치프레스', cell: 'G16' },
  { id: 'dead', name: '데드리프트', cell: 'D30' },
  { id: 'ohp', name: '오버헤드프레스', cell: 'G30' },
];

const WEEK = /^(\d+)주차$/;
const FIRST_ROW = 6;
const LAST_ROW = 40;
// 요일별 시작 열과 그 오른쪽 두 열(중량, 템포)
const DAYS = [['I', 'J', 'K'], ['N', 'O', 'P'], ['S', 'T', 'U'], ['X', 'Y', 'Z'], ['AC', 'AD', 'AE'], ['AH', 'AI', 'AJ']];

function parseDay(cells, [label, weight, tempo]) {
  const blocks = [];
  let block = null;
  for (let row = FIRST_ROW; row <= LAST_ROW; row++) {
    const text = String(cells[label + row]?.v ?? '').trim();
    if (!text) continue;

    const header = text.match(/^((?:메인|보조|삼두|이두)[^:]*?)\s*:\s*(.+)$/);
    if (header) {
      const kind = header[1].replace(/\s+/g, ' ').replace('보조운동A', '보조운동 A');
      const scheme = header[2].match(/^(\d+)\s*x\s*\(?([^)]*)\)?$/);
      block = { kind, name: scheme ? '' : header[2], sets: [], options: [] };
      if (scheme) {
        const reps = scheme[2].replace(/\s+/g, '');
        block.sets = Array.from({ length: +scheme[1] }, () => ({ reps }));
      }
      block.rest = kind.startsWith('메인') || kind.includes('메인') ? 180 : kind === '보조운동 A' ? 120 : 0;
      blocks.push(block);
    } else if (/^SET\s*\d/i.test(text) && block) {
      const ref = weight + row;
      block.sets.push({
        ref,
        // 반복 횟수는 표시 형식(예: General" x 6")에만 들어 있다.
        reps: cells[ref]?.fmt?.match(/x\s*(\d+)/)?.[1] ?? '',
        tempo: String(cells[tempo + row]?.v ?? '').replace(/[()]/g, ''),
      });
    } else if (/택\s*1/.test(text)) {
      // 선택지 안내 줄
    } else if (block && !block.name && !/^\*|:/.test(text)) {
      block.options.push(...text.split(',').map((s) => s.trim()).filter(Boolean));
    } else {
      blocks.push({ note: text.replace(/^\*\s*/, '') });
      block = null;
    }
  }
  return { title: String(cells[label + 5]?.v ?? ''), blocks };
}

export function parseProgram(book) {
  const weeks = Object.keys(book).filter((n) => WEEK.test(n))
    .sort((a, b) => parseInt(a) - parseInt(b))
    .map((sheet) => {
      const { cells, texts } = book[sheet];
      return {
        sheet,
        terms: String(cells.A3?.v ?? '').split('\n').map((s) => s.trim()).filter((s) => s && !s.startsWith('-')),
        coach: texts.filter((t) => !t.startsWith('*')).sort((a, b) => b.length - a.length)[0] ?? '',
        days: DAYS.map((cols) => parseDay(cells, cols)),
      };
    });
  const hasInputs = LIFTS.every((l) => typeof book[RM_SHEET]?.cells[l.cell]?.v === 'number');
  if (!hasInputs || !weeks.length || !weeks[0].days.some((d) => d.blocks.length)) {
    throw new Error("이 파일에서 '1RM입력'과 주차별 시트를 찾지 못했습니다. 거인의비밀 ver.3.0 파일인지 확인해 주세요.");
  }
  return { weeks, rules: String(book['주의사항']?.cells.B5?.v ?? '').trim() };
}

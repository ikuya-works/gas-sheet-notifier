/**
 * 条件判定とメッセージ整形の純粋関数。
 *
 * GASのAPI（SpreadsheetApp / UrlFetchApp など）に一切依存しないため、
 * Node.jsのテストランナーでそのまま検証できる。
 * ファイル末尾で Node 向けにのみ module.exports しており、
 * GAS上ではグローバル関数として参照される。
 */

/** 設定シートの1行をルールに変換する。無効な行は null を返す。 */
function parseRule(row) {
  const column = String(row[0] ?? '').trim();
  const operator = String(row[1] ?? '').trim();
  const rawValue = row[2];

  if (!column || !operator) return null;
  if (!OPERATORS[operator]) {
    throw new Error(`未対応の条件です: ${operator}（対応: ${Object.keys(OPERATORS).join(' / ')}）`);
  }
  return { column: column, operator: operator, value: rawValue };
}

/** 設定シート全体をルール配列に変換する（ヘッダー行は呼び出し側で除外）。 */
function parseRules(rows) {
  const rules = [];
  for (const row of rows) {
    const rule = parseRule(row);
    if (rule) rules.push(rule);
  }
  return rules;
}

/** 日付として解釈できれば Date、できなければ null。 */
function toDate(value) {
  if (value instanceof Date) return isNaN(value.getTime()) ? null : value;
  if (typeof value !== 'string' && typeof value !== 'number') return null;
  const parsed = new Date(value);
  return isNaN(parsed.getTime()) ? null : parsed;
}

/** 数値として解釈できれば number、できなければ null。 */
function toNumber(value) {
  if (typeof value === 'number') return isNaN(value) ? null : value;
  if (typeof value !== 'string') return null;
  const trimmed = value.trim().replace(/,/g, '');
  if (trimmed === '') return null;
  const parsed = Number(trimmed);
  return isNaN(parsed) ? null : parsed;
}

/** 2つの日付の差を日数で返す（時刻は切り捨て）。 */
function daysBetween(from, to) {
  const MS_PER_DAY = 24 * 60 * 60 * 1000;
  const a = Date.UTC(from.getFullYear(), from.getMonth(), from.getDate());
  const b = Date.UTC(to.getFullYear(), to.getMonth(), to.getDate());
  return Math.round((b - a) / MS_PER_DAY);
}

/**
 * 対応する条件。設定シートにこの文字列をそのまま書く。
 * 非エンジニアが編集することを前提に、記号ではなく日本語も用意している。
 */
const OPERATORS = {
  '以下': function (cell, expected) {
    const a = toNumber(cell);
    const b = toNumber(expected);
    return a !== null && b !== null && a <= b;
  },
  '以上': function (cell, expected) {
    const a = toNumber(cell);
    const b = toNumber(expected);
    return a !== null && b !== null && a >= b;
  },
  '等しい': function (cell, expected) {
    return String(cell ?? '').trim() === String(expected ?? '').trim();
  },
  '含む': function (cell, expected) {
    return String(cell ?? '').includes(String(expected ?? ''));
  },
  '空でない': function (cell) {
    return String(cell ?? '').trim() !== '';
  },
  '空である': function (cell) {
    return String(cell ?? '').trim() === '';
  },
  '期限が近い': function (cell, expected, today) {
    const deadline = toDate(cell);
    const within = toNumber(expected);
    if (deadline === null || within === null) return false;
    const remaining = daysBetween(today, deadline);
    return remaining <= within; // 過ぎている場合も対象に含める
  },
};

/** 1行が全ルールを満たすか（AND判定）。 */
function matchRow(rowObject, rules, today) {
  if (rules.length === 0) return false;
  return rules.every(function (rule) {
    if (!(rule.column in rowObject)) {
      throw new Error(`設定シートの列名「${rule.column}」がデータシートに存在しません`);
    }
    return OPERATORS[rule.operator](rowObject[rule.column], rule.value, today);
  });
}

/** ヘッダー行とデータ行から、列名をキーにしたオブジェクト配列を作る。 */
function toObjects(header, rows) {
  const keys = header.map(function (h) {
    return String(h ?? '').trim();
  });
  return rows.map(function (row, index) {
    const obj = {};
    keys.forEach(function (key, i) {
      if (key) obj[key] = row[i];
    });
    obj.__rowNumber = index + 2; // ヘッダーが1行目のため
    return obj;
  });
}

/** 空行（全セルが空）を除外する。 */
function dropEmptyRows(rows) {
  return rows.filter(function (row) {
    return row.some(function (cell) {
      return String(cell ?? '').trim() !== '';
    });
  });
}

/** 条件に合致する行を抽出する。 */
function filterRows(rowObjects, rules, today) {
  return rowObjects.filter(function (rowObject) {
    return matchRow(rowObject, rules, today);
  });
}

/** 通知メッセージを組み立てる。該当0件なら null（＝通知しない）。 */
function buildMessage(matched, options) {
  if (matched.length === 0) return null;

  const title = (options && options.title) || '条件に該当する行があります';
  const columns = (options && options.columns) || [];
  const limit = (options && options.limit) || 20;
  const sheetUrl = options && options.sheetUrl;

  const lines = [`【${title}】該当 ${matched.length} 件`];

  matched.slice(0, limit).forEach(function (row) {
    const parts = columns.map(function (col) {
      return `${col}: ${formatCell(row[col])}`;
    });
    lines.push(`・${parts.join(' / ')}`);
  });

  if (matched.length > limit) {
    lines.push(`…ほか ${matched.length - limit} 件`);
  }
  if (sheetUrl) {
    lines.push(sheetUrl);
  }
  return lines.join('\n');
}

/** セルの値を通知向けに整形する。 */
function formatCell(value) {
  if (value === null || value === undefined || value === '') return '(空)';
  if (value instanceof Date) {
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, '0');
    const d = String(value.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof value === 'number') return value.toLocaleString('ja-JP');
  return String(value);
}

// Node.jsでのテスト用。GAS実行時は module が存在しないため無視される。
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    parseRule: parseRule,
    parseRules: parseRules,
    toDate: toDate,
    toNumber: toNumber,
    daysBetween: daysBetween,
    matchRow: matchRow,
    toObjects: toObjects,
    dropEmptyRows: dropEmptyRows,
    filterRows: filterRows,
    buildMessage: buildMessage,
    formatCell: formatCell,
    OPERATORS: OPERATORS,
  };
}

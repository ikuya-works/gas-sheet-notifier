const test = require('node:test');
const assert = require('node:assert/strict');

const {
  parseRule,
  parseRules,
  toNumber,
  toDate,
  daysBetween,
  matchRow,
  toObjects,
  dropEmptyRows,
  filterRows,
  buildMessage,
  formatCell,
} = require('../src/logic.js');

const TODAY = new Date('2026-08-09T00:00:00');

test('parseRule: 列名と条件からルールを作る', () => {
  assert.deepEqual(parseRule(['在庫数', '以下', 5]), {
    column: '在庫数',
    operator: '以下',
    value: 5,
  });
});

test('parseRule: 空行は null を返す', () => {
  assert.equal(parseRule(['', '', '']), null);
  assert.equal(parseRule([null, null, null]), null);
});

test('parseRule: 未対応の条件はエラーになる', () => {
  assert.throws(() => parseRule(['在庫数', 'より小さい', 5]), /未対応の条件/);
});

test('parseRules: 空行を飛ばして複数ルールを作る', () => {
  const rules = parseRules([
    ['在庫数', '以下', 5],
    ['', '', ''],
    ['ステータス', '等しい', '未対応'],
  ]);
  assert.equal(rules.length, 2);
  assert.equal(rules[1].column, 'ステータス');
});

test('toNumber: カンマ区切りの文字列も数値にする', () => {
  assert.equal(toNumber('1,200'), 1200);
  assert.equal(toNumber(42), 42);
  assert.equal(toNumber('abc'), null);
  assert.equal(toNumber(''), null);
});

test('toDate: 文字列とDateを日付にする', () => {
  assert.equal(toDate('2026-08-15').getFullYear(), 2026);
  assert.equal(toDate('不正な日付'), null);
  assert.equal(toDate(null), null);
});

test('daysBetween: 時刻を無視して日数差を返す', () => {
  assert.equal(daysBetween(new Date('2026-08-09T23:00:00'), new Date('2026-08-12T01:00:00')), 3);
  assert.equal(daysBetween(new Date('2026-08-12'), new Date('2026-08-09')), -3);
});

test('条件「以下」「以上」', () => {
  const row = { 在庫数: 3 };
  assert.ok(matchRow(row, [{ column: '在庫数', operator: '以下', value: 5 }], TODAY));
  assert.ok(!matchRow(row, [{ column: '在庫数', operator: '以上', value: 5 }], TODAY));
});

test('条件「等しい」は前後の空白を無視する', () => {
  const row = { ステータス: ' 未対応 ' };
  assert.ok(matchRow(row, [{ column: 'ステータス', operator: '等しい', value: '未対応' }], TODAY));
});

test('条件「含む」', () => {
  const row = { 備考: '至急対応が必要' };
  assert.ok(matchRow(row, [{ column: '備考', operator: '含む', value: '至急' }], TODAY));
  assert.ok(!matchRow(row, [{ column: '備考', operator: '含む', value: '完了' }], TODAY));
});

test('条件「空である」「空でない」', () => {
  assert.ok(matchRow({ 担当者: '  ' }, [{ column: '担当者', operator: '空である' }], TODAY));
  assert.ok(matchRow({ 担当者: '田中' }, [{ column: '担当者', operator: '空でない' }], TODAY));
});

test('条件「期限が近い」は期限切れも対象に含める', () => {
  const rule = { column: '期日', operator: '期限が近い', value: 3 };
  assert.ok(matchRow({ 期日: '2026-08-11' }, [rule], TODAY), '2日後は対象');
  assert.ok(matchRow({ 期日: '2026-08-05' }, [rule], TODAY), '期限切れも対象');
  assert.ok(!matchRow({ 期日: '2026-08-20' }, [rule], TODAY), '11日後は対象外');
});

test('複数条件はANDで判定される', () => {
  const rules = [
    { column: '在庫数', operator: '以下', value: 5 },
    { column: 'ステータス', operator: '等しい', value: '販売中' },
  ];
  assert.ok(matchRow({ 在庫数: 3, ステータス: '販売中' }, rules, TODAY));
  assert.ok(!matchRow({ 在庫数: 3, ステータス: '終売' }, rules, TODAY));
});

test('存在しない列名を指定するとエラーになる', () => {
  assert.throws(
    () => matchRow({ 在庫数: 3 }, [{ column: '在庫すう', operator: '以下', value: 5 }], TODAY),
    /存在しません/
  );
});

test('ルールが0件なら何も該当しない', () => {
  assert.ok(!matchRow({ 在庫数: 0 }, [], TODAY));
});

test('toObjects: ヘッダーをキーにして行番号を付与する', () => {
  const objects = toObjects(['商品名', '在庫数'], [['りんご', 3], ['みかん', 10]]);
  assert.equal(objects[0].商品名, 'りんご');
  assert.equal(objects[0].__rowNumber, 2, 'ヘッダーの次は2行目');
  assert.equal(objects[1].__rowNumber, 3);
});

test('dropEmptyRows: 全セルが空の行を除外する', () => {
  const rows = dropEmptyRows([['りんご', 3], ['', ''], [null, null], ['みかん', 0]]);
  assert.equal(rows.length, 2);
});

test('filterRows: 条件に合う行だけを返す', () => {
  const rows = toObjects(
    ['商品名', '在庫数'],
    [['りんご', 3], ['みかん', 10], ['ぶどう', 0]]
  );
  const matched = filterRows(rows, [{ column: '在庫数', operator: '以下', value: 5 }], TODAY);
  assert.deepEqual(matched.map((r) => r.商品名), ['りんご', 'ぶどう']);
});

test('buildMessage: 該当0件なら null（＝通知しない）', () => {
  assert.equal(buildMessage([], { title: '在庫警告' }), null);
});

test('buildMessage: 件数と明細を含むメッセージを作る', () => {
  const matched = [{ 商品名: 'りんご', 在庫数: 3 }];
  const message = buildMessage(matched, { title: '在庫警告', columns: ['商品名', '在庫数'] });
  assert.match(message, /【在庫警告】該当 1 件/);
  assert.match(message, /・商品名: りんご \/ 在庫数: 3/);
});

test('buildMessage: 件数が多いときは省略して残数を示す', () => {
  const matched = Array.from({ length: 25 }, (_, i) => ({ 商品名: `商品${i}` }));
  const message = buildMessage(matched, { columns: ['商品名'], limit: 20 });
  assert.match(message, /…ほか 5 件/);
  assert.equal(message.split('\n').filter((l) => l.startsWith('・')).length, 20);
});

test('buildMessage: シートURLがあれば末尾に付ける', () => {
  const message = buildMessage([{ 商品名: 'りんご' }], {
    columns: ['商品名'],
    sheetUrl: 'https://example.com/sheet',
  });
  assert.ok(message.endsWith('https://example.com/sheet'));
});

test('formatCell: 空・日付・数値を読みやすく整形する', () => {
  assert.equal(formatCell(''), '(空)');
  assert.equal(formatCell(null), '(空)');
  assert.equal(formatCell(new Date('2026-08-09T12:34:56')), '2026-08-09');
  assert.equal(formatCell(1234567), '1,234,567');
  assert.equal(formatCell('テキスト'), 'テキスト');
});

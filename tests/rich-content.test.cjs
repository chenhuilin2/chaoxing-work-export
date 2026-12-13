const test = require('node:test');
const assert = require('node:assert/strict');
const {
  normalizeRichContent,
  resolveImageUrl,
  richContentToText,
  stripAnswerLabel,
  stripOptionPrefix,
  stripQuestionPrefix,
} = require('../.tmp/test/src/extractors/rich-content.js');

test('normalizeRichContent merges adjacent text with identical styles', () => {
  const result = normalizeRichContent([
    { type: 'break' },
    { type: 'text', text: ' 题' },
    { type: 'text', text: '干 ' },
    { type: 'break' },
    { type: 'break' },
  ]);
  assert.deepEqual(result, [
    { type: 'text', text: ' 题干 ' },
  ]);
});

test('normalizeRichContent 修剪尾部被空白文本挡住的换行（Word 空行修复）', () => {
  // 学习通题干 HTML 末尾常残留：换行 + 纯空白文本，导出 Word 会在题目与选项间多出空行
  const result = normalizeRichContent([
    { type: 'text', text: '信息安全管理是一个怎样的过程？' },
    { type: 'break' },
    { type: 'text', text: '\n ' },
  ]);
  assert.deepEqual(result, [
    { type: 'text', text: '信息安全管理是一个怎样的过程？' },
  ]);
});

test('normalizeRichContent 修剪首部空白，但保留图片前的换行', () => {
  // 首部空白 + 换行应被修剪
  const lead = normalizeRichContent([
    { type: 'text', text: ' ' },
    { type: 'break' },
    { type: 'text', text: '题干' },
  ]);
  assert.deepEqual(lead, [{ type: 'text', text: '题干' }]);

  // 尾部图片不是空白，其前面的换行必须保留（图片另起一行）
  const tail = normalizeRichContent([
    { type: 'text', text: '题干' },
    { type: 'break' },
    { type: 'image', url: 'https://example.com/a.png', alt: '' },
  ]);
  assert.deepEqual(tail, [
    { type: 'text', text: '题干' },
    { type: 'break' },
    { type: 'image', url: 'https://example.com/a.png', alt: '' },
  ]);
});

test('prefix strippers preserve normalized rich content', () => {
  const question = stripQuestionPrefix([{ type: 'text', text: '12.【单选题】 TCP 属于哪一层？' }]);
  assert.equal(richContentToText(question), 'TCP 属于哪一层？');

  const option = stripOptionPrefix([{ type: 'text', text: 'A. 传输层' }]);
  assert.equal(option.key, 'A');
  assert.equal(richContentToText(option.content), '传输层');

  const answer = stripAnswerLabel([{ type: 'text', text: '正确答案：A' }]);
  assert.equal(richContentToText(answer), 'A');
});

test('stripQuestionPrefix 去掉带分值的题型标记「(单选题, 4分)」', () => {
  // 学习通 h3：「9. <span class="colorShallow">(单选题, 4分)</span> 题干」，
  // 旧正则只认「(单选题)」，会在题干开头残留「, 4分)」
  const question = stripQuestionPrefix([
    { type: 'text', text: '9. (单选题, 4分) 以下麦克斯韦方程组中表示变化的磁场一定伴随有电场的方程是' },
  ]);
  assert.equal(richContentToText(question), '以下麦克斯韦方程组中表示变化的磁场一定伴随有电场的方程是');

  const essay = stripQuestionPrefix([{ type: 'text', text: '11. （简答题，20分）一半径为 R 的铜薄圆盘' }]);
  assert.equal(richContentToText(essay), '一半径为 R 的铜薄圆盘');
});

test('resolveImageUrl 在 https 页面把 http 图片地址升级为 https', () => {
  // http 图片在 https 页面里显示时会被浏览器自动升级，但 fetch() 会被混合内容拦截，导出时图片整张丢失
  const fakeImage = (src, baseURI) => ({
    currentSrc: src,
    src,
    ownerDocument: { baseURI },
    getAttribute: () => null,
  });
  const origin = 'http://p.ananas.chaoxing.com/star3/origin/c86aedf2bf7ec0c1dbfb9fe09fdeeae0.png';
  assert.equal(
    resolveImageUrl(fakeImage(origin, 'https://mooc1-api.chaoxing.com/mooc-ans/mooc2/work/preview')),
    origin.replace('http:', 'https:'),
  );
  // http 页面保持原样
  assert.equal(resolveImageUrl(fakeImage(origin, 'http://mooc1.chaoxing.com/work')), origin);
});

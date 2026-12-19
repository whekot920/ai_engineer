const b = $input.first().json.body;
if (!b || typeof b !== 'object') throw Error('缺少请求体');
for (const k of ['task_id','customer_name','product','platform','audience','goal']) {
  if (typeof b[k] !== 'string' || !b[k].trim()) throw Error('缺少字段 ' + k);
}
for (const k of ['price','budget','days']) {
  if (!Number.isFinite(b[k]) || b[k] <= 0) throw Error('需要正数 ' + k);
}
const prompt = '根据客户数据写中文 Markdown 方案。包含需求、策略、内容、预算、排期和评估。' +
  '预算分项相加必须等于总额。不得虚构功能、体验或承诺销量。资料缺失写待确认。';
const request = {
  model: 'deepseek-ai/DeepSeek-V4-Flash',
  stream: false,
  messages: [{ role: 'system', content: prompt },
             { role: 'user', content: JSON.stringify(b) }]
};
return [{json: {brief:b, request}}];

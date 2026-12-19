const r = $input.first().json;
const b = $('客户需求').first().json.brief;
const choice = r.choices?.[0];
const plan = choice?.message?.content;
if (choice?.finish_reason !== 'stop' || typeof plan !== 'string' || !plan.trim()) {
  throw Error('模型没有返回完整方案');
}
return [{json:{
  ...b, model_call_id:r.id, model:r.model, marketing_plan:plan,
  prompt_tokens:r.usage?.prompt_tokens ?? null,
  completion_tokens:r.usage?.completion_tokens ?? null,
  total_tokens:r.usage?.total_tokens ?? null,
  status:'success', review_status:'pending', created_at:new Date().toISOString()
}}];

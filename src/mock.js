const b = $input.first().json.brief;
return [{json:{id:'mock-01', model:'offline-demo',
  choices:[{finish_reason:'stop',message:{content:
    '# ' + b.customer_name + '｜' + b.product + '\n\n模拟方案，仅供测试。平台为' + b.platform}}],
  usage:{prompt_tokens:0,completion_tokens:0,total_tokens:0}}}];

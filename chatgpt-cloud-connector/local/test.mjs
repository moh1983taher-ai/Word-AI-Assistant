import assert from 'node:assert/strict';
import { createRelay } from './server.mjs';
const token = 'test-token-'.repeat(4);
const server = createRelay({ token });
await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
const base = 'http://127.0.0.1:' + server.address().port;
const word = 'https://moh1983taher-ai.github.io';
const ext = 'chrome-extension://' + 'a'.repeat(32);
async function call(path, body, origin = word, auth = token) {
  const r = await fetch(base + path, {
    method: body === undefined ? 'GET' : 'POST',
    headers: { Origin: origin, Authorization: 'Bearer ' + auth, 'Content-Type': 'application/json' },
    ...(body === undefined ? {} : { body: JSON.stringify(body) })
  });
  return { status: r.status, data: await r.json() };
}
try {
  assert.equal((await call('/v1/status',undefined,word,'wrong')).status,401);
  assert.equal((await call('/v1/status',undefined,'https://evil.example')).status,403);
  await call('/v1/heartbeat',{composerReady:true},ext);
  assert.equal((await call('/v1/status')).data.composerReady,true);
  const {data:{readinessId}} = await call('/v1/readiness',{wordChatId:'word-1'});
  assert.deepEqual((await call('/v1/next?readiness=1',undefined,ext)).data.readinessIds,[readinessId]);
  await call('/v1/readiness/confirm',{readinessIds:[readinessId],composerReady:true},ext);
  assert.equal((await call('/v1/readiness/'+readinessId)).data.ready,true);
  const {status,data:{jobId}} = await call('/v1/jobs',{prompt:'اختبار',wordChatId:'word-1',readinessId});
  assert.equal(status,202);
  assert.equal((await call('/v1/jobs',{prompt:'duplicate',wordChatId:'word-1',readinessId})).status,409);
  assert.equal((await call('/v1/next?readiness=1',undefined,ext)).data.job.id,jobId);
  assert.equal((await call('/v1/next?readiness=1',undefined,ext)).data.job,null);
  await call('/v1/jobs/'+jobId+'/ready',{},ext);
  await call('/v1/jobs/'+jobId+'/progress',{partialAnswer:'جزء'},ext);
  assert.equal((await call('/v1/jobs/'+jobId+'/result',{answer:'الجواب',conversationUrl:'https://chatgpt.com/c/test'},ext)).data.completed,true);
  assert.equal((await call('/v1/jobs/'+jobId)).data.answer,'الجواب');
  assert.equal((await call('/v1/sessions/word-1')).data.conversationUrl,'https://chatgpt.com/c/test');
  console.log('Local relay HTTP integration passed');
} finally { await new Promise(resolve=>server.close(resolve)); }

const t = require('utest@1.0.0');
const outlook = require('outlook@1.0.0');

t.test('send requires recipient', async () => {
  const r = await outlook.send({ subject: 'x', text: 'y' });
  t.expect(r.ok).toBe(false);
});

module.exports = { run: async (opts) => { await t.run(Object.assign({ quiet: true }, opts)); t.reset(); } };

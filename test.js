const t = require('utest@latest');
const outlook = require('outlook@latest');

t.test('send requires recipient', async () => {
  const r = await outlook.send({ subject: 'x', text: 'y' });
  t.expect(r.ok).toBe(false);
});

module.exports = { run: async (opts) => { await t.run(Object.assign({ quiet: true }, opts)); t.reset(); } };

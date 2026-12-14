// bun install --frozen-lockfile --ignore-scripts && bun run bundle
// Bundle only synchronous codecs and the XML parser for the QuickJS sandbox.
const licenses = await Promise.all([
  'node_modules/fflate/LICENSE',
  'node_modules/xmlchars/LICENSE',
  // The npm tarball omits this file. Source: lddubeau/saxes@211fa0ebec9b628affc09219199639887174bfc3.
  'scripts/saxes.LICENSE',
].map(async path => `${path}\n${(await Bun.file(path).text()).trim()}`));

const result = await Bun.build({
  entrypoints: ['scripts/deps.mjs'],
  target: 'browser',
  format: 'esm',
  define: { TextEncoder: 'undefined', TextDecoder: 'undefined' },
  banner: `// Generated with bun run bundle. Do not edit.\n/*\n${licenses.join('\n\n')}\n*/`,
  plugins: [{
    name: 'bounded-inflate',
    setup(build) {
      // A fixed 'out' bounds allocations, but upstream silently truncates and can
      // keep decoding an arbitrarily long block. Stop on the first excess byte.
      build.onLoad({ filter: /fflate\/esm\/browser\.js$/ }, async ({ path }) => {
        let contents = await Bun.file(path).text();
        for (const [needle, condition] of [
          ['for (;; lpos = pos) {', 'bt >= buf.length'],
          ['var end = bt + add;', 'end > buf.length'],
          ['// Copy over uncompressed data', 'bt + l > buf.length'],
        ]) {
          if (contents.split(needle).length !== 2) throw Error('Review fflate output bounds before upgrading');
          contents = contents.replace(needle, `${needle}\nif (${condition}) throw Error('Invalid ZIP expansion size');`);
        }
        return { contents, loader: 'js' };
      });
    },
  }],
});
if (!result.success) throw new AggregateError(result.logs, 'Cannot bundle Office dependencies');
const output = await result.outputs[0].text();
// If the onLoad hook did not run, the bundle would decode without a size bound.
if (output.split('Invalid ZIP expansion size').length !== 4) throw Error('Expected the bounded-inflate patch exactly 3 times in the bundle');
await Bun.write('dev.openagentd/_deps.js', output);

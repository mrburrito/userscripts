const { closeSync, existsSync, mkdirSync, openSync, readFileSync, unlinkSync, writeFileSync } = require('node:fs');
const { dirname, join, resolve } = require('node:path');

const root = resolve(__dirname, '..');
const [slug, ...extra] = process.argv.slice(2);
if (!slug || extra.length || !/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(slug)) {
  console.error('Usage: npm run new:script -- my-customization');
  process.exitCode = 1;
} else {
  const name = slug.split('-').map(word => word[0].toUpperCase() + word.slice(1)).join(' ');
  const files = [
    ['example.user.js', `userscripts/${slug}.user.js`],
    ['example.md', `docs/${slug}.md`],
    ['example.test.cjs', `tests/${slug}/smoke.test.cjs`],
  ];
  const written = [];

  try {
    const outputs = files.map(([template, target]) => {
      const path = join(root, target);
      if (existsSync(path)) throw new Error(`Already exists: ${target}`);
      const content = readFileSync(join(root, 'templates', template), 'utf8')
        .replaceAll('__SCRIPT_NAME__', name)
        .replaceAll('__SCRIPT_SLUG__', slug);
      return { path, target, content };
    });

    for (const { path, content } of outputs) {
      mkdirSync(dirname(path), { recursive: true });
      const file = openSync(path, 'wx');
      written.push(path);
      try {
        writeFileSync(file, content);
      } finally {
        closeSync(file);
      }
    }

    for (const { target } of outputs) console.log(`Created ${target}`);
  } catch (error) {
    for (const path of written.reverse()) {
      try {
        unlinkSync(path);
      } catch (cleanupError) {
        console.error(`Could not remove ${path}: ${cleanupError.message}`);
      }
    }
    console.error(error.message);
    process.exitCode = 1;
  }
}

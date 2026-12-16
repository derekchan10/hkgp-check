import { readFile, writeFile } from 'node:fs/promises';

const root = new URL('../', import.meta.url);
const files = {
    excel: 'static/vendor/xlsx.full.min.js',
    pinyin: 'static/vendor/pinyin-pro-3.29.5.min.js',
    match: 'static/script.js',
};

async function inlineScript(path) {
    const source = await readFile(new URL(path, root), 'utf8');
    if (/<\/?script\b/i.test(source)) {
        throw new Error('Cannot embed a literal script tag in ' + path);
    }
    // SheetJS includes raw control characters in its legacy character tables.
    const code = source.replace(/[\x00-\x08\x0b-\x1f]/g, char =>
        '\\x' + char.charCodeAt(0).toString(16).padStart(2, '0'));
    // Require the browser export even when an embedded browser injects a module loader.
    const browserCode = path === files.match ? code :
        '(function (module, exports, define) {\n' + code + '\n}).call(window);';
    return '    <script>\n' + browserCode + '\n    </script>';
}

const [template, scripts] = await Promise.all([
    readFile(new URL('templates/match.html', root), 'utf8'),
    Promise.all(Object.values(files).map(inlineScript)),
]);
if (!template.includes('/* match-files */ {}') || !template.includes('    <!-- match-scripts -->')) {
    throw new Error('Missing script placeholders in templates/match.html');
}
const html = template
    .replace('/* match-files */ {}', JSON.stringify(files))
    .replace('    <!-- match-scripts -->', () => scripts.join('\n'));
await writeFile(new URL('index.html', root), html);

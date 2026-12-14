import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const SKILLS = [
  ['connector-suite-dsh', '读写已打开的 WPS 或 Office 文档：列出文档，仅在用户明确授权后绑定，再读写和回读核对。'],
  ['connector-suite-dsh-wps', '通过 Connector Suite DSH 操作已绑定的 WPS 表格或文字文档。'],
  ['connector-suite-dsh-office', '通过 Connector Suite DSH 操作已绑定的 Excel 或 Word 文档。'],
];

/** Register bundled instructions without installing files into a user skill directory. */
export function registerBundledSkills(ctx, root = join(dirname(fileURLToPath(import.meta.url)), 'skills')) {
  const disposers = [];
  try {
    for (const [name, description] of SKILLS) {
      const directory = join(root, name);
      const path = join(directory, 'SKILL.md');
      const text = readFileSync(path, 'utf8');
      const match = /^---\s*\r?\n([\s\S]*?)\r?\n---\s*\r?\n?([\s\S]*)$/.exec(text);
      if (!match || !new RegExp(`^name:\\s*${name}\\s*$`, 'm').test(match[1])) {
        throw new Error(`Invalid bundled skill frontmatter: ${path}`);
      }
      disposers.push(ctx.skills.register({
        name, description, path, content: match[2], source: 'bundled',
        resourceBase: { kind: 'directory', path: directory },
      }));
    }
  } catch (error) {
    for (const dispose of disposers.reverse()) dispose();
    throw error;
  }
  return () => { for (const dispose of disposers.reverse()) dispose(); };
}

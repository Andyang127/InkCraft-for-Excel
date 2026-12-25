import { describe, expect, it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {
  removePublishXml,
  toWpsFileUrl,
  upsertPublishXml,
  writePublishXmlAtomic
} from '../../src/InkCraft.Wps/tools/publishXml';

describe('publishXml', () => {
  it('createsPublishXmlAndMissingParentDir_Utf8NoBom', () => {
    const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'inkcraft-wps-'));
    try {
      const target = path.join(tmpRoot, '张三', 'jsaddons', 'publish.xml');
      const xml = upsertPublishXml(null, {
        name: 'InkCraft',
        type: 'et',
        url: toWpsFileUrl(path.join(tmpRoot, '张三', 'wps')),
        version: '0.1.0'
      });

      writePublishXmlAtomic(target, xml);

      expect(fs.existsSync(target)).toBe(true);
      const rawBytes = fs.readFileSync(target);
      // Must NOT start with UTF-8 BOM (EF BB BF)
      expect(!(rawBytes[0] === 0xef && rawBytes[1] === 0xbb && rawBytes[2] === 0xbf)).toBe(true);
      const text = rawBytes.toString('utf8');
      expect(text).toContain('name="InkCraft"');
      expect(text).toContain('type="et"');
      expect(text).toContain('enable="true"');
    } finally {
      fs.rmSync(tmpRoot, { recursive: true, force: true });
    }
  });

  it('preservesUnrelatedJsPluginNodes_OnUpsertAndRemove', () => {
    const existing = `<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
  <jsplugin name="OtherAddin" type="et" url="http://127.0.0.1:9000/" version="1.2.0"/>
</jsplugins>
`;
    const added = upsertPublishXml(existing, {
      name: 'InkCraft',
      type: 'et',
      url: 'file:///C:/Users/Test/AppData/Local/InkCraft/wps/',
      version: '0.1.0'
    });
    expect(added).toContain('name="OtherAddin"');
    expect(added).toContain('name="InkCraft"');

    const removed = removePublishXml(added, 'InkCraft');
    expect(removed).toContain('name="OtherAddin"');
    expect(removed).not.toContain('name="InkCraft"');
  });

  it('uriEncodesChinesePathCorrectly_ForFileUrl', () => {
    const url = toWpsFileUrl('C:\\Users\\张三\\AppData\\Local\\InkCraft\\wps');
    expect(url).toBe('file:///C:/Users/%E5%BC%A0%E4%B8%89/AppData/Local/InkCraft/wps/');
  });
});

import fs from 'node:fs';
import path from 'node:path';

export interface WpsPluginEntry {
  name: string;
  type: 'et' | 'wps' | 'wpp';
  url: string;
  version: string;
}

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function toWpsFileUrl(localDirPath: string): string {
  const absolute = path.resolve(localDirPath);
  const normalized = absolute.replace(/\\/g, '/').replace(/\/+$/, '');
  const segments = normalized.split('/');
  const encoded = segments
    .map((seg, idx) => (idx === 0 && /^[A-Za-z]:$/.test(seg) ? seg : encodeURIComponent(seg)))
    .join('/');
  return `file:///${encoded}/`;
}

export function upsertPublishXml(existingXml: string | null, entry: WpsPluginEntry): string {
  const isHttp = /^https?:\/\//i.test(entry.url);
  const tag = isHttp ? 'jspluginonline' : 'jsplugin';
  const nodeLine =
    `  <${tag} name="${escapeXmlAttr(entry.name)}" ` +
    `type="${escapeXmlAttr(entry.type)}" ` +
    `url="${escapeXmlAttr(entry.url)}" ` +
    `version="${escapeXmlAttr(entry.version)}" ` +
    `enable="true"/>`;

  if (!existingXml || !/<jsplugins\b/i.test(existingXml)) {
    return `<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n${nodeLine}\n</jsplugins>\n`;
  }

  // Expand self-closing <jsplugins/> before inserting
  const expanded = existingXml.replace(/<jsplugins\b([^>]*)\/>/i, '<jsplugins$1>\n</jsplugins>');
  const cleaned = removePublishXml(expanded, entry.name);
  return cleaned.replace(/<\/jsplugins>/i, `${nodeLine}\n</jsplugins>`);
}

export function removePublishXml(existingXml: string, pluginName: string): string {
  const escapedName = escapeRegExp(escapeXmlAttr(pluginName));
  // Matches both <jsplugin> and <jspluginonline>, self-closing or paired, double or single quotes
  const pattern = new RegExp(
    `[ \\t]*<jsplugin(?:online)?\\b[^>]*\\bname=(?:"${escapedName}"|'${escapedName}')[^>]*(?:\\/>|>[\\s\\S]*?<\\/jsplugin(?:online)?>)[ \\t]*\\r?\\n?`,
    'gi'
  );
  return existingXml.replace(pattern, '');
}

export function writePublishXmlAtomic(xmlPath: string, content: string): void {
  const dir = path.dirname(xmlPath);
  fs.mkdirSync(dir, { recursive: true });

  if (fs.existsSync(xmlPath)) {
    fs.copyFileSync(xmlPath, `${xmlPath}.bak`);
  }

  const tmpPath = `${xmlPath}.tmp`;
  const normalizedContent = content.replace(/^\uFEFF/, '');
  fs.writeFileSync(tmpPath, Buffer.from(normalizedContent, 'utf8'));
  fs.renameSync(tmpPath, xmlPath);
}

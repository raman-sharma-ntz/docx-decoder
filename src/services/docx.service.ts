import AdmZip from 'adm-zip';
import fs from 'fs-extra';
import { diffWords } from 'diff';
import path from 'path';
import mammoth from 'mammoth';

export class DocxService {
  private static htmlToDocxXml(html: string): string {
    return html
      .replace(/<p>/g, '<w:p><w:r><w:t>')
      .replace(/<\/p>/g, '</w:t></w:r></w:p>')
      .replace(/\n/g, '');
  }

  static async getDocxHtml(outDir: string) {
    const docXml = path.join(outDir, 'word', 'document.xml');
    if (!(await fs.pathExists(docXml))) {
      throw new Error('word/document.xml missing in extracted folder');
    }
    const xml = await fs.readFile(docXml, 'utf-8');

    return xml.replace(/<[^>]+>/g, ' ');
  }

  static async extractDocx(file: string, outDir: string) {
    const zip = new AdmZip(file);
    await fs.ensureDir(outDir);
    zip.extractAllTo(outDir, true);
  }

  static async readDocumentText(outDir: string): Promise<string> {
    const documentXml = path.join(outDir, 'word', 'document.xml');
    let xml = await fs.readFile(documentXml, 'utf-8');

    return xml
      .replace(/<w:p[^>]*>/g, '<p>')
      .replace(/<\/w:p>/g, '</p>')
      .replace(/<w:t[^>]*>/g, '')
      .replace(/<\/w:t>/g, '')
      .replace(/<[^>]+>/g, '');
  }

  static async updateDocumentText(outDir: string, newHtml: string) {
    const documentXml = path.join(outDir, 'word', 'document.xml');
    const newXml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body>${this.htmlToDocxXml(newHtml)}</w:body></w:document>`;
    await fs.writeFile(documentXml, newXml);
  }

  static async saveVersionInsideDocx(outDir: string, versionData: any) {
    const versionPath = path.join(outDir, 'customXml', 'versions.json');
    await fs.ensureDir(path.dirname(versionPath));

    let existing = [];
    if (await fs.pathExists(versionPath)) {
      existing = JSON.parse(await fs.readFile(versionPath, 'utf-8'));
    }

    existing.push(versionData);
    await fs.writeFile(versionPath, JSON.stringify(existing, null, 2), 'utf-8');
  }
  static async rebuildDocx(outDir: string, output: string) {
    const zip = new AdmZip();
    const add = async (dir: string, base = '') => {
      for (const f of await fs.readdir(dir)) {
        const p = path.join(dir, f);
        const rel = path.join(base, f);
        const st = await fs.stat(p);
        if (st.isDirectory()) await add(p, rel);
        else zip.addLocalFile(p, path.dirname(rel));
      }
    };
    await add(outDir);
    zip.writeZip(output);
  }

  static async injectTrackedChanges(
    outDir: string,
    oldText: string,
    newText: string,
    author: string
  ) {
    const xmlBody = this.diffToTrackedXml(oldText, newText, author);
    const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body><w:p>${xmlBody}</w:p></w:body></w:document>`;
    await fs.writeFile(path.join(outDir, 'word', 'document.xml'), xml);
    await this.enableTrackChanges(outDir);
  }

  static async enableTrackChanges(folder: string) {
    const settingsPath = path.join(folder, 'word', 'settings.xml');
    let xml = '';
    if (await fs.pathExists(settingsPath))
      xml = await fs.readFile(settingsPath, 'utf-8');
    else
      xml = `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>`;
    if (!xml.includes('<w:trackRevisions'))
      xml = xml.replace(
        '</w:settings>',
        `<w:trackRevisions w:val="true"/></w:settings>`
      );
    await fs.writeFile(settingsPath, xml);
  }

  static async diffToTrackedXml(
    oldText: string,
    newText: string,
    author: string
  ) {
    const diffs = diffWords(oldText, newText);
    return diffs
      .map((part, i) => {
        const id = i + 1;
        if (part.added)
          return `<w:ins w:id="${id}" w:author="${author}" w:date="${new Date().toISOString()}">
          <w:r><w:t>${this.escapeXml(part.value)}</w:t></w:r></w:ins>`;
        if (part.removed)
          return `<w:del w:id="${id}" w:author="${author}" w:date="${new Date().toISOString()}">
          <w:r><w:delText>${this.escapeXml(
            part.value
          )}</w:delText></w:r></w:del>`;
        return `<w:r><w:t>${this.escapeXml(part.value)}</w:t></w:r>`;
      })
      .join('');
  }

  private static escapeXml(s: string) {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
}

import type { Request, Response } from 'express';
import path from 'node:path';
import { DocxService } from '../services/docx.service';
import fsExtra from 'fs-extra/esm';
import fs from 'fs';
import AdmZip from 'adm-zip';

// https://chatgpt.com/share/6910804f-4748-800f-a054-f903f7e0ce89

const UPLOAD = 'uploads';

export class DocxController {
  static async uploadDocx(req: any, res: Response) {
    try {
      const docxFile = (req.files as any)?.docx;
      if (!docxFile) return res.status(400).send('No file uploaded');

      const buffer: Buffer = docxFile.data;
      if (!(buffer instanceof Buffer)) throw new Error('File data not Buffer');

      const id = Date.now().toString();
      const savePath = path.join(UPLOAD, `${id}.docx`);
      await fsExtra.ensureDir(UPLOAD);

      await fs.writeFileSync(savePath, buffer);

      try {
        const zip = new AdmZip(savePath);
        zip.getEntries();
      } catch (err) {
        throw new Error('Invalid DOCX (corrupted ZIP structure)');
      }

      const outDir = path.join(UPLOAD, id);
      await DocxService.extractDocx(savePath, outDir);
      const html = await DocxService.getDocxHtml(outDir);
      res.render('editor', { title: 'Edit DOCX', layout: 'layout', id, html });
    } catch (err) {
      console.error('Upload error:', err);
      res.status(500).send('Error uploading DOCX: ' + (err as Error).message);
    }
  }

  static async saveDocx(req: any, res: Response) {
    const id = req.params.id;
    const folder = path.join(UPLOAD, id);
    const newHtml = req.body.html;
    const oldHtml = req.session?.lastHtml ?? '';
    await DocxService.injectTrackedChanges(folder, oldHtml, newHtml, 'Raman');
    const output = path.join(UPLOAD, `${id}_tracked.docx`);
    await DocxService.rebuildDocx(folder, output);
    req.session.lastHtml = newHtml;
    res.json({ ok: true, download: `/download/${id}` });
  }

  static async listVersions(req: Request, res: Response) {
    const { tempDir } = req.query;
    const versionFile = path.join(
      tempDir as string,
      'customXml',
      'versions.json'
    );
    if (await fsExtra.pathExists(versionFile)) {
      const versions = await fsExtra.readJSON(versionFile);
      res.json(versions);
    } else {
      res.json([]);
    }
  }
}

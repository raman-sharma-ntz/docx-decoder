import type { Request, Response } from "express";
import path from "node:path";
import fsExtra from "fs-extra";
import AdmZip from "adm-zip";
import { DocxService } from "../services/docx.service";

const UPLOAD = "uploads";

export class DocxController {
  static async uploadDocx(req: any, res: Response) {
    try {
      const file = req.files?.docx;
      if (!file) return res.status(400).send("No file uploaded");

      if (!(file.data instanceof Buffer))
        throw new Error("Invalid file buffer");

      const id = Date.now().toString();
      const savePath = path.join(UPLOAD, `${id}.docx`);

      await fsExtra.ensureDir(UPLOAD);
      await fsExtra.writeFile(savePath, file.data);

      // validate zip
      try {
        const zip = new AdmZip(savePath);
        zip.getEntries();
      } catch (err) {
        console.error("Not a valid docx", err);
        return res.status(400).send("Invalid DOCX uploaded");
      }

      const extractDir = path.join(UPLOAD, id);
      await DocxService.extractDocx(savePath, extractDir);

      // read display HTML for editor (mammoth)
      const html = await DocxService.getDocxHtml(extractDir);

      // store raw text in session as a fallback (we primarily use extracted doc XML)
      if (!req.session) req.session = {};
      req.session.lastDocText = await DocxService.readDocumentText(extractDir);
      req.session.uploadedExtractDir = extractDir;

      // load versions if any
      const versionPath = path.join(extractDir, "customXml", "versions.json");
      let versions: any[] = [];
      if (await fsExtra.pathExists(versionPath)) {
        versions = await fsExtra.readJSON(versionPath);
      }

      res.render("editor", {
        title: "Edit DOCX",
        layout: "layout",
        id,
        html,
        versions,
      });
    } catch (err: any) {
      console.error("Upload error:", err);
      res.status(500).send("Error uploading DOCX: " + (err.message || err));
    }
  }

  // Save takes id and editedHtml in body
  static async saveDocx(req: any, res: Response) {
    try {
      const id = req.params.id;
      const editedHtml = req.body.html;

      console.log("Save request:", { id, htmlLength: editedHtml?.length });

      if (typeof editedHtml !== "string")
        return res.status(400).json({ error: "Missing edited HTML" });

      const extractDir = path.join(UPLOAD, id);
      if (!(await fsExtra.pathExists(extractDir))) {
        return res
          .status(404)
          .json({ error: "Original extracted docx not found" });
      }

      // Make backup of original document.xml
      const docPath = path.join(extractDir, "word", "document.xml");
      if (await fsExtra.pathExists(docPath)) {
        await fsExtra.copy(
          docPath,
          path.join(extractDir, "word", `document.xml.bak-${Date.now()}`)
        );
      }

      // Apply tracked changes (writes document.xml inside extractDir)
      await DocxService.applyTrackedChangesFromHtml(
        extractDir,
        editedHtml,
        "Web Editor"
      );

      // Save version metadata
      const versionDir = path.join(extractDir, "customXml");
      await fsExtra.ensureDir(versionDir);
      const versionPath = path.join(versionDir, "versions.json");

      let versions: any[] = [];
      if (await fsExtra.pathExists(versionPath))
        versions = await fsExtra.readJSON(versionPath);

      const newVersion = {
        id: versions.length + 1,
        timestamp: new Date().toISOString(),
        note: "Saved edit with tracked changes",
      };
      versions.push(newVersion);
      await fsExtra.writeJSON(versionPath, versions, { spaces: 2 });

      // Rebuild tracked docx
      const output = path.join(UPLOAD, `${id}_tracked.docx`);
      await DocxService.rebuildDocx(extractDir, output);

      // Update session stored text
      if (req.session) {
        req.session.lastDocText = await DocxService.readDocumentText(
          extractDir
        );
      }

      res.json({
        ok: true,
        download: `/docx/download/${id}`,
        version: newVersion,
        message: "Document saved successfully with tracked changes",
      });
    } catch (err: any) {
      console.error("Save error:", err);
      res.status(500).json({
        error: "Error saving document",
        details: err.message,
      });
    }
  }

  static async listVersions(req: Request, res: Response) {
    try {
      const { tempDir } = req.query;
      if (!tempDir) return res.json([]);

      const versionFile = path.join(
        tempDir as string,
        "customXml",
        "versions.json"
      );

      if (!(await fsExtra.pathExists(versionFile))) return res.json([]);

      const versions = await fsExtra.readJSON(versionFile);
      res.json(versions);
    } catch (err: any) {
      console.error("listVersions error:", err);
      res.status(500).json({
        error: "Error reading versions",
        details: err.message,
      });
    }
  }
}

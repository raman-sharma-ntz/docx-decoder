import path from "node:path";
import { Router } from "express";
import { DocxController } from "../controllers/docx.controlller";
import { DiffService } from "../services/diff.service";

const router: Router = Router();
const UPLOAD = "uploads";

router.post("/upload", DocxController.uploadDocx);
router.post("/save/:id", DocxController.saveDocx);
router.get("/versions", DocxController.listVersions);
router.get("/download/:id", (req, res) => {
  const filePath = path.join(UPLOAD, `${req.params.id}_tracked.docx`);
  if (!require("fs").existsSync(filePath)) {
    return res.status(404).send("File not found");
  }
  res.download(filePath);
});
router.post("/diff-preview/:id", DiffService.diffPreview);

export default router;

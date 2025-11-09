import multer from 'multer';
import fs from 'fs-extra';
import path from 'node:path';
import { Router } from 'express';
import { DocxController } from '../controllers/docx.controlller';

const router: Router = Router();
const UPLOAD = 'uploads';
const upload = multer({ dest: 'uploads/' });

router.post('/upload', DocxController.uploadDocx);

router.post('/save/:id', DocxController.saveDocx);

router.get('/versions', DocxController.listVersions);

router.get('/download/:id', (req, res) => {
  res.download(path.join(UPLOAD, `${req.params.id}_tracked.docx`));
});

export default router;

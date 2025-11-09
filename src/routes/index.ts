import { Router } from 'express';
import docxRoutes from './docx.routes';

const router: Router = Router();

router.get('/', (req, res) => {
  res.render('index', { title: 'Upload DOCX', layout: 'layout' });
});

router.use('/docx', docxRoutes);

export default router;

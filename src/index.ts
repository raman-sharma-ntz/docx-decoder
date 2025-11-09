import path from 'node:path';
import express from 'express';
import { config } from 'dotenv';
import fileUpload from 'express-fileupload';
import expressLayouts from 'express-ejs-layouts';

import routes from './routes';

config({});

const app = express();
const PORT: number = parseInt(process.env.PORT || '4000', 10);

app.use(
  fileUpload({
    useTempFiles: false,
    preserveExtension: true,
    createParentPath: true,
  })
);
app.use(express.urlencoded({ extended: true }));
app.use(express.json());
app.use(express.static(path.join(process.cwd(), 'public')));
app.set('view engine', 'ejs');
app.use(expressLayouts);

app.set('views', path.join(process.cwd(), 'src', 'views'));

app.use('/', routes);

app.listen(PORT, () => {
  console.log(`Server is running at http://localhost:${PORT}`);
});

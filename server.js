const express = require('express');
const multer = require('multer');
const path = require('path');

const filtrarExcel = require('./functions/filterData');

const app = express();
const port = 3000;

const storage = multer.memoryStorage();

const upload = multer({
  storage,
  fileFilter: (req, file, cb) => {
    if (!file.originalname.match(/\.(xlsx)$/)) {
      return cb(new Error('Solo archivos de Excel (.xlsx) están permitidos.'));
    }
    cb(null, true);
  }
});

app.use(express.static(path.join(__dirname, 'public')));

// Endpoint de subida
app.post('/upload', upload.single('excel'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).send('No se subió ningún archivo.');
    }

    const outputWorkbook = await filtrarExcel(req.file.buffer);

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      'attachment; filename=filtrado_resultado.xlsx'
    );

    await outputWorkbook.xlsx.write(res);
    res.end();
  } catch (error) {
    console.error('Error en el servidor:', error);
    res.status(500).send('Ocurrió un error al procesar el archivo.');
  }
});

app.listen(port, () => {
  console.log(`Servidor corriendo en http://localhost:${port}`);
});
import express from 'express';
import cors from 'cors';
import extractTextRoute from './routes/extractText.js';
import downloadRoute from './routes/download.js';

const app = express();
const PORT = process.env.PORT || 3000;

// Middleware
app.use(
  cors({
    origin: '*', // ✅ Permite todas las fuentes
    methods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'], // ✅ Métodos permitidos
    allowedHeaders: ['Content-Type', 'Authorization'], // ✅ Cabeceras permitidas
  })
);

app.use(express.json());
app.use('/uploads', express.static('uploads'));

// Rutas
app.use('/extract-text', extractTextRoute);
app.use('/generar-dcp', downloadRoute);

app.get('/', (req, res) => {
  res.send('🌍 API Node para extraer texto de archivos Word');
});

const server = app.listen(PORT, () => {
  console.log(`🚀 Servidor corriendo en http://localhost:${PORT}`);
});

server.setTimeout(60000); // ⏰ 60 segundos de timeout

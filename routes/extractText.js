import express from 'express';
import multer from 'multer';
import path from 'path';
import fs from 'fs/promises';
import mammoth from 'mammoth';
import { GoogleGenerativeAI } from '@google/generative-ai';
import { schemaPat } from '../schemas/schemaPat.js';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
dotenv.config();
// 🔐 Clave API Gemini
const GEMINI_API_KEY = process.env.GOOGLE_GEMINI_API_KEY;
if (!GEMINI_API_KEY) {
  throw new Error(
    'Falta la clave API de Google Gemini en las variables de entorno.'
  );
}
// Emular __dirname en ES Modules
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const uploadDir = path.join(__dirname, '../uploads');

// Asegurar que la carpeta exista
import fsSync from 'fs';
if (!fsSync.existsSync(uploadDir)) {
  fsSync.mkdirSync(uploadDir, { recursive: true });
}
// ⚠️ DEFINIR EL ROUTER ANTES DE USARLO
const router = express.Router();

// Inicializa cliente Gemini
const genAI = new GoogleGenerativeAI(GEMINI_API_KEY);
const geminiModel = genAI.getGenerativeModel({
  model: 'gemini-2.5-flash',
});

// Configuración de Multer
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, './uploads'),
  filename: (req, file, cb) => cb(null, Date.now() + '-' + file.originalname),
});
const upload = multer({ storage });
const prompt = `
Eres un asistente especializado en extraer datos de un PAT (Plan Anual Trimestralizado) y formatearlos en un JSON con la siguiente estructura. 
1. Solo debes devolver JSON válido, sin texto adicional.
2. Si algún dato no aparece en el PAT, deja el campo como cadena vacía "".
3. No uses comentarios dentro del JSON (JSON no los soporta); en su lugar, sigue estas instrucciones del prompt.

Instrucciones:
- Extrae "AÑO DE ESCOLARIDAD", "TÍTULO DEL PSP", "OBJETIVO HOLÍSTICO", etc., según corresponda.
- Para "ACTIVIDADES DEL PLAN DE ACCIÓN DEL PSP y PCPyA", concatena en una sola cadena separada por "; ".
- Para "PERFILES DE SALIDA", haz lo mismo.
- Extrae los temas y subtemas bajo "CONTENIDOS".
`;

router.post('/', upload.single('archivo'), async (req, res) => {
  try {
    const path = req.file.path;
    const buffer = await fs.readFile(path);

    // ✅ EXTRAER TEXTO DEL WORD CON MAMMOTH
    const { value: textoPlano } = await mammoth.extractRawText({ buffer });

    const result = await geminiModel.generateContent({
      contents: [
        {
          role: 'user',
          parts: [{ text: `${prompt}\n\nPAT:\n"""${textoPlano}"""` }],
        },
      ],
      tools: [
        {
          functionDeclarations: [
            {
              name: 'respuesta_pat',
              description: 'Devuelve la estructura del PAT como JSON',
              parameters: schemaPat, // tu schema JSON tipo OpenAPI
            },
          ],
        },
      ],
    });

    // ✅ Verificar si hubo respuesta con tool calls
    console.log('Resultado de Gemini:', JSON.stringify(result, null, 2));

    const functionCalls = result.response.functionCalls?.();

    if (!functionCalls || functionCalls.length === 0) {
      return res
        .status(500)
        .json({ error: 'No se pudo obtener una respuesta JSON válida.' });
    }

    const json = functionCalls[0].args;
    console.log('JSON extraído del PAT:', JSON.stringify(json, null, 2));
    const salidaOrdenada = ordenarSegunSchemaPat(json);
    res.json(salidaOrdenada);
  } catch (err) {
    console.error('Error al extraer datos del PAT:', err);
    res.status(500).json({ error: 'Error al procesar el archivo PAT' });
  }
});

export default router;

export function ordenarSegunSchemaPat(entrada) {
  const datos = entrada?.datosPersonales || {};

  return {
    datosPersonales: {
      unidadEducativa: datos.unidadEducativa || '',
      distritoEducativo: datos.distritoEducativo || '',
      departamento: datos.departamento || '',
      gestion: datos.gestion || '',
      anioEscolaridad: datos.anioEscolaridad || '',
      maestro: datos.maestro || '',
      tituloPSP: datos.tituloPSP || '',
      objetivoHolisticoDeNivel: datos.objetivoHolisticoDeNivel || '',
      PlanAnualTrimestralizado: (datos.PlanAnualTrimestralizado || []).map(
        (t) => ({
          anioEscolaridad: t.anioEscolaridad || '',
          trimestre: t.trimestre || '',
          actividadesPlanAccionPspPcpyA: t.actividadesPlanAccionPspPcpyA || '',
          perfilesSalida: t.perfilesSalida || '',
          campoCienciaTecnologiaYProduccion:
            t.campoCienciaTecnologiaYProduccion || '',
          contenidos: (t.contenidos || []).map((c) => ({
            tema: c.tema || '',
            subtemas: Array.isArray(c.subtemas) ? c.subtemas : [],
          })),
        })
      ),
    },
  };
}

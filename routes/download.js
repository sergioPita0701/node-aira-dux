import express from 'express';
import fs from 'fs';
import path from 'path';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { crearDocumentoWord } from '../utils/crearWord.js';
import { fileURLToPath } from 'url';
import { schemaDocumento } from '../schemas/schemaDocumento.js';
import { GoogleGenerativeAI } from '@google/generative-ai';
import dotenv from 'dotenv';
dotenv.config();
// 🔐 Clave API Gemini
const GEMINI_API_KEY = process.env.GOOGLE_GEMINI_API_KEY;
if (!GEMINI_API_KEY) {
  throw new Error(
    'Falta la clave API de Google Gemini en las variables de entorno.'
  );
}
const router = express.Router();

// 🛠️ Función para asegurar que el directorio exista
const ensureUploadDirExists = () => {
  const uploadDir = path.join(process.cwd(), 'uploads');
  if (!fs.existsSync(uploadDir)) {
    fs.mkdirSync(uploadDir, { recursive: true });
  }
  return uploadDir;
};
// 🔐 Clave API Gemini

const genAI = new GoogleGenerativeAI(GEMINI_API_KEY);
const geminiModel = genAI.getGenerativeModel({
  model: 'gemini-2.5-flash',
});

export function generarPromptDesdeDatos(datos) {
  const {
    datosPersonales: {
      unidadEducativa = 'N/A',
      distritoEducativo = 'N/A',
      departamento = 'N/A',
      gestion = 'N/A',
      anioEscolaridad = 'N/A',
      maestro = 'N/A',
      director = 'N/A',
      mes = '',
      semana = '4 semanas',
      tituloPSP = '',
      objetivoHolisticoDeNivel = '',
      PlanAnualTrimestralizado = [],
    } = {},
  } = datos;

  return `
Eres un asistente educativo. Tu tarea es completar un objeto JSON con estructura fija. No modifiques los datos proporcionados, solo completa los campos faltantes según el siguiente esquema.

### Datos que ya tienes:
Unidad Educativa: ${unidadEducativa}
Distrito Educativo: ${distritoEducativo}
Departamento: ${departamento}
Gestión: ${gestion}
Año de Escolaridad: ${anioEscolaridad}
Mes: ${mes}
Semana: ${semana}
Maestro/a: ${maestro}
Objetivo Holístico de Nivel: ${objetivoHolisticoDeNivel}
Director /a: ${director}
Título del PSP: ${tituloPSP}
Trimestres planificados:

${PlanAnualTrimestralizado.map(
  (t) => `
Trimestre: ${t.trimestre}
Campo: ${t.campoCienciaTecnologiaYProduccion}
Perfil de salida: ${t.perfilesSalida}
Actividades: ${t.actividadesPlanAccionPspPcpyA}
Contenidos:
${t.contenidos
  .map(
    (c) => `- Tema: ${c.tema}
  Subtemas: ${c.subtemas.join(', ')}`
  )
  .join('\n')}
`
).join('\n')}

### Campos que debes generar automáticamente:
- semana: (string) es la duracion en semanas del PDC, Ejemplo "4 semanas".
- mes: (string) Mes correspondiente al PDC.
- director: (string) Nombre del director/a de la unidad educativa.
- actividadPSP: (string) Actividad central del Proyecto Socioproductivo.
- actividadPCA: (string) Actividad principal del Proyecto Curricular Anual.
- contenidos: {
    titulo: (string),
    subtemas: (string[])
  }
- objetivoHolistico: (string)
- orientacionesMetodologicas: {
    practica: string[], 
    teoria: string[],
    valoracion: string[],
    produccion: string[]
  }
- criteriosEvaluacion: {
    ser: string[],
    saber: string[],
    hacer: string[],
    decidir: string[]
  }
  #Recuerda que debes redactar el objetivo holístico(ya tienes de objetivo general) y
    y   planificar siguiendo los 4 momentos metodológicos práctica,
    teoría, valoración y producción. los verbos correspondientes 
    a las secciones de práctica, teoría, valoración y producción 
    deben estar en la forma conjugada del verbo en primera persona 
    del plural (nosotros/as) en presente de indicativo.
    EJEMPLO: analizamos, reflexionamos, etc. Sin embargo, 
    las secciones de criterios de evaluación, como ser, saber, 
    hacer y decidir, deben redactarse en presente de indicativo, 
    en tercera persona del singular ejemplo: reconoce, realiza, expresa, 
    participa, etc. No debes redactar con “el estudiante”, sino directamente 
    la acción. Y no debes añadir más subtítulos a los 4 momentos metodológicos.   

- actividadesInclusion: string[]
- recursos: string[]
- producto: string[]
#La planificación debe incluir (ACTIVIDADES LÚDICAS, EJERCICIOS EN CLASE, ETC) 
para garantizar un aprendizaje significativo y adaptado a la grado academico." 
Recuerda que debes redactar el objetivo holístico y planificar siguiendo 
los 4 momentos metodológicos práctica, teoría, valoración y producción. 
los verbos correspondientes a las secciones de práctica, teoría, valoración y 
producción deben estar en la forma conjugada del verbo en primera persona del 
plural (nosotros/as) en presente de indicativo. Sin embargo, 
las secciones de criterios de evaluación, como ser, saber, hacer y decidir, 
deben redactarse en presente de indicativo, en tercera persona del singular 
(él, ella, usted). No debes redactar con “el estudiante”, 
sino directamente la acción. Y no debes añadir más subtítulos
### Instrucciones:
1. Devuelve un **único objeto JSON válido** con todos los campos del esquema completado.
2. No incluyas comentarios ni explicaciones fuera del JSON.
3. Los campos que ya están deben mantenerse igual.
4. Los arrays deben tener **al menos un elemento**.
5. Si algún campo no aplica, usa una cadena vacía ("").

Devuelve solo el JSON, sin explicaciones.
`;
}

// 📥 Ruta para generar y descargar el documento
router.post('/', async (req, res) => {
  try {
    const datos = req.body;
    const prompt = generarPromptDesdeDatos(datos);
    // Opcional: validar estructura del JSON antes de continuar
    const result = await geminiModel.generateContent({
      contents: [
        {
          role: 'user',
          parts: [{ text: prompt }],
        },
      ],
      tools: [
        {
          functionDeclarations: [
            {
              name: 'respuesta_PDC',
              description: 'Genera un JSON con los datos del contenido PDC',
              parameters: schemaDocumento, // tu schema JSON tipo OpenAPI
            },
          ],
        },
      ],
    });

    const functionCalls = result.response.functionCalls?.();

    const rawText = prompt;
    if (!functionCalls || functionCalls.length === 0) {
      return res.status(500).json({
        error: 'No se pudo obtener una respuesta JSON válida.',
        textoGenerado: rawText, // Esto te muestra lo que Gemini generó
        repuestaCruda: JSON.stringify(result.response, null, 2),
      });
    }

    const json = functionCalls[0].args;
    const nombreArchivo = `pdc-${Date.now()}.docx`;
    console.log('📄 Generando documento Word con los datos:', json);
    const filePath = await crearDocumentoWord(json, nombreArchivo);
    res.download(filePath, nombreArchivo); // Fuerza descarga
  } catch (err) {
    console.error('❌ Error al generar el documento:', err);
    res.status(500).json({ error: 'No se pudo generar el documento Word' });
  }
});

export default router;

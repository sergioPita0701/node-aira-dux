import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  ShadingType,
  VerticalAlign,
} from 'docx';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

// ✅ Habilitar __dirname en módulos ES
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// ✅ Crear carpeta si no existe
const documentsDir = path.resolve(__dirname, '../documents');
if (!fs.existsSync(documentsDir)) {
  fs.mkdirSync(documentsDir, { recursive: true });
  console.log('📁 Carpeta "documents" creada.');
}

// ✅ Helper para texto en negrita
const bold = (text) => new TextRun({ text, bold: true });
const grayBackground = {
  shading: {
    type: ShadingType.CLEAR,
    fill: 'D9E1F2', // gris claro
  },
};
const headerStyle = {
  shading: {
    type: ShadingType.CLEAR,
    fill: 'D9E1F2', // gris claro
  },
  verticalAlign: VerticalAlign.CENTER,
};
export const crearDocumentoWord = async (nombreArchivo = 'documento.docx') => {
  const table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({ children: [bold('DATOS REFERENCIALES:')] }),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            verticalAlign: VerticalAlign.TOP,
            children: [
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Distrito: ', bold: true }),
                  new TextRun('Poroma'),
                ],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Maestro/a encargado: ', bold: true }),
                  new TextRun('Paola Mondocorre'),
                ],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Nivel Educativo: ', bold: true }),
                  new TextRun('Secundario'),
                ],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Mes: ', bold: true }),
                  new TextRun('Abril'),
                ],
              }),
            ],
          }),
          new TableCell({
            verticalAlign: VerticalAlign.TOP,
            children: [
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Unidad Educativa: ', bold: true }),
                  new TextRun('Rafael Campos de Luje'),
                ],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Semana: ', bold: true }),
                  new TextRun('del 31 de marzo al 11 de abril'),
                ],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Director/a: ', bold: true }),
                  new TextRun('Lic. Aurelio Portillo Machaca'),
                ],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({ text: 'Año de escolaridad: ', bold: true }),
                  new TextRun('2do'),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                spacing: { after: 100 },
                children: [
                  new TextRun({
                    text: 'PROYECTO SOCIOPRODUCTIVO:',
                    bold: true,
                  }),
                ],
              }),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph('EL HUERTO ESCOLAR UN ESPACIO PARA CONSTRUIR PAZ'),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'Actividad de Proyecto Socioproductivo',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'Actividad de Plan de Convivencia Armónica Pacífica',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph({
                children: [
                  new TextRun(
                    'Realizar un taller en el huerto escolar para enseñar técnicas de resolución de conflictos de manera pacífica y respetuosa.'
                  ),
                ],
              }),
            ],
          }),
          new TableCell({
            children: [
              new Paragraph({
                children: [
                  new TextRun(
                    'Realizar campañas de sensibilización sobre el buen trato en la comunidad educativa.'
                  ),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'CONTENIDOS Y EJES ARTICULADORES',
                    bold: true,
                  }),
                ],
              }),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'NÚMEROS RACIONALES EN LA COMUNIDAD',
                    bold: true,
                  }),
                ],
              }),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph('•\tEl origen de los números racionales'),
              new Paragraph('•\tEl conjunto de los números racionales'),
              new Paragraph('•\tLos números racionales en la recta numérica'),
              new Paragraph(
                '•\tRepresentación gráfica y relación de orden de los números racionales'
              ),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'OBJETIVO HOLISTICO:',
                    bold: true,
                  }),
                ],
              }),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph(
                'Practicamos el valor de la responsabilidad, a partir del análisis de la definición de fracción y número racional en el huerto escolar, a partir de la graficación de las mismas, que permiten potenciar mejorar la resolución del cálculo de operaciones con números racionales, para mejorar los espacios de producción en el huerto escolar.'
              ),
            ],
            columnSpan: 2,
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'ORIENTACIONES METODOLÓGICAS',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'CRITERIOS DE EVALUACIÓN',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          // Orientaciones metodológicas
          new TableCell({
            children: [
              new Paragraph({
                children: [new TextRun({ text: 'PRÁCTICA', bold: true })],
              }),
              new Paragraph(
                '❖ Practicamos el armado de diferentes rompecabezas por tiempos definidos.'
              ),
              new Paragraph(
                '❖ Visitamos el huerto escolar para fraccionar el mismo y repartir parcelas a cada curso.'
              ),
              new Paragraph({
                children: [new TextRun({ text: 'TEORÍA', bold: true })],
              }),
              new Paragraph(
                '❖ Definimos fracciones, a partir del análisis de la visita al huerto escolar.'
              ),
              new Paragraph(
                '❖ Estudiamos la recta numérica de números racionales'
              ),
              new Paragraph(
                '❖ Representamos gráficamente a los números racionales, a partir de dibujos en el huerto escolar.'
              ),
              new Paragraph({
                children: [new TextRun({ text: 'VALORACIÓN', bold: true })],
              }),
              new Paragraph(
                '❖ Realizamos un análisis de la aplicación de los números racionales en nuestro cotidiano vivir, a través de una lluvia de ideas por cada estudiante.'
              ),
              new Paragraph({
                children: [new TextRun({ text: 'PRODUCCIÓN', bold: true })],
              }),
              new Paragraph(
                '❖ Realizamos la representación gráfica de diferentes números racionales en nuestros cuadernos.'
              ),
              new Paragraph(
                '❖ Ubicamos números en la recta de números racionales.'
              ),
            ],
          }),
          // Criterios de evaluación
          new TableCell({
            children: [
              new Paragraph({
                children: [new TextRun({ text: 'SER:', bold: true })],
              }),
              new Paragraph(
                '• Demuestra responsabilidad en el desarrollo de las actividades dentro y fuera del aula.'
              ),
              new Paragraph({
                children: [new TextRun({ text: 'SABER:', bold: true })],
              }),
              new Paragraph('• Conoce la definición de números racionales.'),
              new Paragraph({
                children: [new TextRun({ text: 'HACER:', bold: true })],
              }),
              new Paragraph(
                '• Grafica números racionales en su cuaderno y la pizarra.'
              ),
              new Paragraph({
                children: [new TextRun({ text: 'DECIDIR:', bold: true })],
              }),
              new Paragraph(
                '• Mejora los espacios de producción del huerto escolar, aplicando sus conocimientos de números racionales.'
              ),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'ACTIVIDADES DE INCLUSIÓN',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: [
              new Paragraph(
                '❖ Graficamos diferentes números racionales en la pizarra con los estudiantes que tienen dificultades, para explicarles de forma individual en la misma.'
              ),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'RECURSOS/MATERIALES:',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: [
              new Paragraph(
                'Cuadernos, carpetas, lápiz, borrador, tajador, textos del ministerio de educación'
              ),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: 'PRODUCTO',
                    bold: true,
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: [
              new Paragraph('Cuaderno de apuntes'),
              new Paragraph(
                'Números racionales representados en forma analítica y gráfica'
              ),
            ],
          }),
        ],
      }),
    ],
  });

  const doc = new Document({
    sections: [{ properties: {}, children: [table] }],
  });

  const buffer = await Packer.toBuffer(doc);
  const outputPath = path.join(documentsDir, nombreArchivo);
  fs.writeFileSync(outputPath, buffer);
  console.log(`📄 Documento generado en ${outputPath}`);
  return outputPath;
};

import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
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
export const crearDocumentoWord = async (
  data,
  nombreArchivo = 'documento.docx'
) => {
  const d = data.datosPersonales;
  const subtemas = data.contenidos.subtemas;

  const table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            columnSpan: 2,
            children: [
              new Paragraph({ children: [bold('DATOS REFERENCIALES:')] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            verticalAlign: VerticalAlign.TOP,
            children: [
              new Paragraph({
                children: [
                  bold('Distrito: '),
                  new TextRun(d.distritoEducativo),
                ],
              }),
              new Paragraph({
                children: [
                  bold('Maestro/a encargado: '),
                  new TextRun(d.maestro),
                ],
              }),
              new Paragraph({
                children: [
                  bold('Nivel Educativo: '),
                  new TextRun('Secundario'),
                ],
              }),
              new Paragraph({
                children: [bold('Mes: '), new TextRun(d.mes)],
              }),
            ],
          }),
          new TableCell({
            verticalAlign: VerticalAlign.TOP,
            children: [
              new Paragraph({
                children: [
                  bold('Unidad Educativa: '),
                  new TextRun(d.unidadEducativa),
                ],
              }),
              new Paragraph({
                children: [bold('Semana: '), new TextRun(d.semana)],
              }),
              new Paragraph({
                children: [bold('Director/a: '), new TextRun(d.director)],
              }),
              new Paragraph({
                children: [
                  bold('Año de escolaridad: '),
                  new TextRun(d.anioEscolaridad),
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
            columnSpan: 2,
            children: [
              new Paragraph({ children: [bold('PROYECTO SOCIOPRODUCTIVO:')] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: [new Paragraph(data.tituloPSP)],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                children: [bold('Actividad de Proyecto Socioproductivo')],
              }),
            ],
          }),
          new TableCell({
            ...grayBackground,
            children: [
              new Paragraph({
                children: [
                  bold('Actividad de Plan de Convivencia Armónica Pacífica'),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [new Paragraph(data.actividadPSP)],
          }),
          new TableCell({
            children: [new Paragraph(data.actividadPCA)],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            columnSpan: 2,
            children: [
              new Paragraph({
                children: [bold('CONTENIDOS Y EJES ARTICULADORES')],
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
              new Paragraph({ children: [bold(data.contenidos.titulo)] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: subtemas.map((t) => new Paragraph('• ' + t)),
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...grayBackground,
            columnSpan: 2,
            children: [
              new Paragraph({ children: [bold('OBJETIVO HOLISTICO:')] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: [new Paragraph(data.objetivoHolistico)],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({
                children: [bold('ORIENTACIONES METODOLÓGICAS')],
              }),
            ],
          }),
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({ children: [bold('CRITERIOS DE EVALUACIÓN')] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph({ children: [bold('PRÁCTICA')] }),
              ...data.orientacionesMetodologicas.practica.map(
                (p) => new Paragraph(p)
              ),
              new Paragraph({ children: [bold('TEORÍA')] }),
              ...data.orientacionesMetodologicas.teoria.map(
                (t) => new Paragraph(t)
              ),
              new Paragraph({ children: [bold('VALORACIÓN')] }),
              ...data.orientacionesMetodologicas.valoracion.map(
                (v) => new Paragraph(v)
              ),
              new Paragraph({ children: [bold('PRODUCCIÓN')] }),
              ...data.orientacionesMetodologicas.produccion.map(
                (p) => new Paragraph(p)
              ),
            ],
          }),
          new TableCell({
            children: [
              new Paragraph({ children: [bold('SER:')] }),
              ...data.criteriosEvaluacion.ser.map(
                (x) => new Paragraph('• ' + x)
              ),
              new Paragraph({ children: [bold('SABER:')] }),
              ...data.criteriosEvaluacion.saber.map(
                (x) => new Paragraph('• ' + x)
              ),
              new Paragraph({ children: [bold('HACER:')] }),
              ...data.criteriosEvaluacion.hacer.map(
                (x) => new Paragraph('• ' + x)
              ),
              new Paragraph({ children: [bold('DECIDIR:')] }),
              ...data.criteriosEvaluacion.decidir.map(
                (x) => new Paragraph('• ' + x)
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
              new Paragraph({ children: [bold('ACTIVIDADES DE INCLUSIÓN')] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: data.actividadesInclusion.map(
              (p) => new Paragraph('❖ ' + p)
            ),
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [
              new Paragraph({ children: [bold('RECURSOS/MATERIALES:')] }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: data.recursos.map((p) => new Paragraph(p)),
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            ...headerStyle,
            children: [new Paragraph({ children: [bold('PRODUCTO')] })],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 2,
            children: data.producto.map((p) => new Paragraph(p)),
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

export const schemaPat = {
  type: 'object',
  properties: {
    datosPersonales: {
      type: 'object',
      properties: {
        unidadEducativa: { type: 'string' },
        distritoEducativo: { type: 'string' },
        departamento: { type: 'string' },
        gestion: { type: 'string' },
        anioEscolaridad: { type: 'string' },
        maestro: { type: 'string' },
        tituloPSP: { type: 'string' },
        objetivoHolisticoDeNivel: { type: 'string' },
        PlanAnualTrimestralizado: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              anioEscolaridad: { type: 'string' },
              trimestre: { type: 'string' },
              actividadesPlanAccionPspPcpyA: { type: 'string' },
              perfilesSalida: { type: 'string' },
              campoCienciaTecnologiaYProduccion: { type: 'string' },
              contenidos: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    tema: { type: 'string' },
                    subtemas: {
                      type: 'array',
                      items: { type: 'string' },
                    },
                  },
                  required: ['tema', 'subtemas'],
                },
              },
            },
            required: [
              'anioEscolaridad',
              'trimestre',
              'actividadesPlanAccionPspPcpyA',
              'perfilesSalida',
              'campoCienciaTecnologiaYProduccion',
              'contenidos',
            ],
          },
        },
      },
      required: [
        'unidadEducativa',
        'distritoEducativo',
        'departamento',
        'gestion',
        'anioEscolaridad',
        'maestro',
        'tituloPSP',
        'objetivoHolisticoDeNivel',
        'PlanAnualTrimestralizado',
      ],
    },
  },
  required: ['datosPersonales'],
};

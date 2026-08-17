/**
 * Crea automáticamente el formulario de registro de Restaura en Google Forms
 * y una hoja de respuestas vinculada, con las mismas preguntas del sistema en Excel.
 *
 * CÓMO USARLO (una sola vez):
 *   1. Entrá a  script.google.com  con la cuenta de Google de la asociación.
 *   2. Proyecto nuevo → borrá el contenido y pegá TODO este código.
 *   3. Guardá y ejecutá la función  crearFormularioRestaura.
 *   4. Autorizá los permisos cuando lo pida (es tu propia cuenta).
 *   5. En "Registros de ejecución" aparecerán los enlaces del formulario y de la hoja.
 */
function crearFormularioRestaura() {
  var form = FormApp.create('Registro de personas atendidas — Restaura');
  form.setDescription(
    'Formulario de registro de la Asociación Restaura ASORE Internacional. ' +
    'Complete un envío por cada persona atendida.'
  );
  form.setCollectEmail(false);

  // 1. Código de la persona (obligatorio)
  form.addTextItem()
      .setTitle('Código de la persona')
      .setHelpText('Un código único, por ejemplo: P-001, P-002…')
      .setRequired(true);

  // 2. Fecha de ingreso (obligatorio)
  form.addDateItem()
      .setTitle('Fecha de ingreso')
      .setRequired(true);

  // 3. Nombre completo (obligatorio)
  form.addTextItem()
      .setTitle('Nombre completo')
      .setRequired(true);

  // 4. Tipo de documento
  form.addMultipleChoiceItem()
      .setTitle('Tipo de documento')
      .setChoiceValues(['Cédula', 'DIMEX', 'Pasaporte', 'Sin documento']);

  // 5. Número de documento
  form.addTextItem().setTitle('Número de documento');

  // 6. Sexo
  form.addMultipleChoiceItem()
      .setTitle('Sexo')
      .setChoiceValues(['Hombre', 'Mujer', 'Otro', 'Prefiere no decir']);

  // 7. Fecha de nacimiento
  form.addDateItem()
      .setTitle('Fecha de nacimiento')
      .setHelpText('La edad se calcula sola en la hoja de Excel.');

  // 8. Nacionalidad (desplegable)
  form.addListItem()
      .setTitle('Nacionalidad')
      .setChoiceValues(['Costa Rica', 'Nicaragua', 'Otra']);

  // 9. Programa / Modalidad
  form.addMultipleChoiceItem()
      .setTitle('Programa / Modalidad')
      .setChoiceValues([
        'Atención en calle', 'Internamiento', 'Carpa – Puente de Sueños',
        'Dormitorio Municipal', 'Otro'
      ]);

  // 10. Situación al ingreso
  form.addMultipleChoiceItem()
      .setTitle('Situación al ingreso')
      .setChoiceValues(['En situación de calle', 'En riesgo', 'En proceso de reinserción']);

  // 11. Estado del proceso
  form.addMultipleChoiceItem()
      .setTitle('Estado del proceso')
      .setChoiceValues(['Activo', 'En seguimiento', 'Egresado', 'Reinsertado', 'Inactivo']);

  // 12. Instituciones referidas (varias opciones)
  form.addCheckboxItem()
      .setTitle('Instituciones referidas')
      .setChoiceValues(['CCSS', 'IMAS', 'INA', 'ANE', 'IAFA', 'Otra']);

  // 13. Teléfono de contacto
  form.addTextItem().setTitle('Teléfono de contacto');

  // 14. Responsable / Trabajador social
  form.addTextItem()
      .setTitle('Responsable / Trabajador social')
      .setHelpText('Quién realiza el registro.');

  // 15. Observaciones
  form.addParagraphTextItem()
      .setTitle('Observaciones')
      .setHelpText('Notas relevantes del caso.');

  // Crear una hoja de respuestas y vincularla al formulario
  var hoja = SpreadsheetApp.create('Respuestas — Registro Restaura');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, hoja.getId());

  // Mostrar los enlaces
  Logger.log('FORMULARIO (para llenar): ' + form.getPublishedUrl());
  Logger.log('FORMULARIO (para editar): ' + form.getEditUrl());
  Logger.log('HOJA DE RESPUESTAS: ' + hoja.getUrl());
}

// ============================================================================
// CLASSROOM PRO — CUADERNO DE EVALUACIÓN POR CRITERIOS Y RA (FP / ESO / BACH)
// ============================================================================

// GLOBAL CONFIGURATION
const DEFAULT_COURSE_NAME = 'SMR 1º APLOF';
const CONTROL_SHEET_NAME = 'Control';

const MODE_FP = 'FP (Ponderado por RA y Criterio)';
const MODE_ESO_BACH = 'ESO / Bachillerato (Criterios equiponderados)';

const PERIOD_GLOBAL   = 'Curso Completo (Global)';
const PERIOD_EV1      = '1ª Evaluación';
const PERIOD_EV2_ONLY = '2ª Evaluación (Solo trimestre)';
const PERIOD_EV2_ACUM = '2ª Evaluación (Acumulada)';
const PERIOD_EV3_ONLY = '3ª Evaluación (Solo trimestre)';

const NOTEBOOK_TASK_TITLE = 'Cuaderno de clase';
const NOTEBOOK_ITEM_CRITERIA_LABEL = '-> Cuaderno de clase';
const NOTEBOOK_MAX_POINTS_THRESHOLD = 5;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Classroom Pro')
    .addItem('Importar y calcular evaluación', 'runImport')
    .addItem('Recalcular hojas desde pestaña del curso', 'recalculateFromRawSheet')
    .addSeparator()
    .addItem('Exportar fichas de alumnos en PDF (Drive)', 'exportAllStudentCardsToPdf')
    .addSeparator()
    .addItem('Actualizar lista de cursos (Control!B1)', 'refreshCourseDropdown')
    .addToUi();
}

/**
 * Simple trigger handling:
 * 1) 'Control': Course mode auto-detection (B1) and Period/Date filter recalculation (B4, E1:E2).
 * 2) '<Course> - Ficha Alumno': Instant student report refresh when changing student dropdown in B3.
 * 3) '<Course> - Diario': Auto-saving teacher observations in Col 11 (K).
 * 4) '<Course>': Auto-recalculating when editing Criteria (Row 5) or Recuperable (Row 6).
 */
function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();

  // Case 1: Edits in Control sheet
  if (sheetName === CONTROL_SHEET_NAME) {
    const row = e.range.getRow();
    const col = e.range.getColumn();

    if (row === 1 && col === 2) {
      const selectedCourse = String(e.range.getValue() || '').trim();
      if (!selectedCourse) return;
      sheet.getRange('B2').setValue(detectEvaluationMode(selectedCourse));
      return;
    }

    if ((row === 4 && col === 2) || ((row === 1 || row === 2) && col === 5)) {
      recalculateFromRawSheet();
    }
    return;
  }

  // Case 2: Student selector changed in '<Course> - Ficha Alumno' (Cell B3)
  if (sheetName.endsWith(' - Ficha Alumno') && e.range.getRow() === 3 && e.range.getColumn() === 2) {
    const courseBaseName = sheetName.replace(/ - Ficha Alumno$/, '');
    const selectedStudent = String(e.range.getDisplayValue() || '').trim();
    if (selectedStudent) {
      refreshStudentCardOnly(courseBaseName, selectedStudent);
    }
    return;
  }

  // Case 3: User edited Column 11 (K: Notas / Observaciones de Clase) in '<Course> - Diario'
  if (sheetName.endsWith(' - Diario') && e.range.getColumn() === 11 && e.range.getRow() >= 5) {
    const courseBaseName = sheetName.replace(/ - Diario$/, '');
    const row = e.range.getRow();
    const taskTitle = String(sheet.getRange(row, 3).getDisplayValue() || '').trim();
    const noteText = String(e.range.getDisplayValue() || '').trim();

    if (taskTitle) {
      const props = PropertiesService.getDocumentProperties();
      const propKey = `DIARIO_NOTES_${courseBaseName}`;
      let savedNotes = {};
      try {
        savedNotes = JSON.parse(props.getProperty(propKey) || '{}');
      } catch (err) {
        savedNotes = {};
      }

      if (noteText) {
        savedNotes[taskTitle] = noteText;
      } else {
        delete savedNotes[taskTitle];
      }
      props.setProperty(propKey, JSON.stringify(savedNotes));
    }
    return;
  }

  // Case 4: User edited Row 5 (Criteria) or Row 6 (Recuperable) in the raw course sheet
  if (!sheetName.includes(' - ') && e.range.getColumn() >= 3) {
    const editedRow = e.range.getRow();
    if (editedRow === 5 || editedRow === 6) {
      if (editedRow === 5) {
        const colTitle = String(sheet.getRange(3, e.range.getColumn()).getDisplayValue() || '').trim();
        if (colTitle.toLowerCase() === NOTEBOOK_TASK_TITLE.toLowerCase()) {
          const val = String(e.range.getDisplayValue() || '').trim();
          PropertiesService.getDocumentProperties().setProperty(`NB_CRITERIA_${sheetName}`, val);
        }
      }
      recalculateFromRawSheet(sheetName);
    }
  }
}

function detectEvaluationMode(courseName) {
  const upperName = String(courseName || '').toUpperCase();
  const isEsoOrBach = /\bESO\b/.test(upperName) || upperName.includes('BACH');
  return isEsoOrBach ? MODE_ESO_BACH : MODE_FP;
}

/**
 * Formats a JavaScript number with a comma decimal separator for Spanish locale formulas.
 */
function toSpanishFormulaNumber(num) {
  if (typeof num !== 'number' || isNaN(num)) return '0';
  return String(num).replace('.', ',');
}

function parseSpanishDate(input) {
  if (!input || input === '-') return null;
  if (input instanceof Date && !isNaN(input.getTime())) {
    return new Date(input.getFullYear(), input.getMonth(), input.getDate());
  }
  const str = String(input).trim();
  const match = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (match) {
    return new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1]));
  }
  return null;
}

function filterCourseDataByPeriod(courseData, period, ev1End, ev2End) {
  if (!period || period === PERIOD_GLOBAL) {
    return courseData;
  }

  const { students, assignments, gradesMap, submissionLinksMap = {} } = courseData;

  const isInPeriod = (assignment) => {
    const dDue = parseSpanishDate(assignment.dueDateRaw || formatDueDate(assignment.dueDate));
    const dCre = parseSpanishDate(assignment.creationDateRaw || formatCreationDate(assignment.creationTime));
    const refDate = dDue || dCre;
    if (!refDate) return true;

    if (period === PERIOD_EV1) {
      return !ev1End || refDate <= ev1End;
    }
    if (period === PERIOD_EV2_ACUM) {
      return !ev2End || refDate <= ev2End;
    }
    if (period === PERIOD_EV2_ONLY) {
      const afterEv1 = !ev1End || refDate > ev1End;
      const beforeEv2 = !ev2End || refDate <= ev2End;
      return afterEv1 && beforeEv2;
    }
    if (period === PERIOD_EV3_ONLY) {
      return !ev2End || refDate > ev2End;
    }
    return true;
  };

  const filteredRegularAndItems = assignments.filter(a => !a.isNotebookSummary && isInPeriod(a));
  const nbSummaryTemplate = assignments.find(a => a.isNotebookSummary);

  const finalAssignments = [...filteredRegularAndItems];
  const finalGradesMap = { ...gradesMap };

  if (nbSummaryTemplate) {
    const periodNbItems = filteredRegularAndItems.filter(a => a.isNotebookItem);
    const activePeriodNbItems = periodNbItems.filter(nt =>
      students.some(st => typeof gradesMap[`${nt.id}_${st.id}`] === 'number')
    );

    if (activePeriodNbItems.length > 0) {
      const periodMaxPts = Number(
        activePeriodNbItems.reduce((sum, nt) => sum + (nt.maxPoints || 0), 0).toFixed(2)
      );

      students.forEach(student => {
        let earnedSum = 0;
        let gradedMaxSum = 0;
        activePeriodNbItems.forEach(nt => {
          const g = gradesMap[`${nt.id}_${student.id}`];
          if (typeof g === 'number') {
            earnedSum += g;
            gradedMaxSum += nt.maxPoints;
          }
        });

        finalGradesMap[`${nbSummaryTemplate.id}_${student.id}`] = gradedMaxSum > 0
          ? Number(((earnedSum / gradedMaxSum) * periodMaxPts).toFixed(2))
          : '-';
      });

      finalAssignments.push({
        ...nbSummaryTemplate,
        maxPoints: periodMaxPts
      });
    }
  }

  return {
    students,
    assignments: finalAssignments,
    gradesMap: finalGradesMap,
    submissionLinksMap,
    notebookTasksCount: courseData.notebookTasksCount,
    notebookTotalMaxPoints: courseData.notebookTotalMaxPoints
  };
}

/**
 * Main orchestrator function supporting both FP and ESO/Bachillerato
 */
function runImport() {
  const settings = getControlSettings();
  if (!settings.courseName) return;

  const { courseName: targetCourseName, evalMode, notebookThreshold, period, ev1End, ev2End } = settings;
  const isEsoBach = (evalMode === MODE_ESO_BACH);

  const allActiveCourses = fetchAllPages(
    params => Classroom.Courses.list(params),
    'courses',
    { teacherId: 'me', courseStates: ['ACTIVE'] }
  );

  updateDropdownWithCourses(allActiveCourses);

  const course = allActiveCourses.find(c => c.name.toLowerCase().includes(targetCourseName.toLowerCase()));
  if (!course) {
    SpreadsheetApp.getUi().alert(
      `No se encontró ningún curso activo que coincida con: "${targetCourseName}".\n\nUsa el desplegable de la celda B1 en "${CONTROL_SHEET_NAME}" o ejecuta "Actualizar lista de cursos".`
    );
    return;
  }

  const controlSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONTROL_SHEET_NAME);
  if (controlSheet) {
    if (course.alternateLink) {
      controlSheet.getRange('C1')
        .setFormula(`=HYPERLINK("${course.alternateLink}"; "Abrir curso en Classroom ↗")`)
        .setFontWeight('bold')
        .setFontColor('#1a73e8')
        .setVerticalAlignment('middle');
      controlSheet.setColumnWidth(3, 200);
    } else {
      controlSheet.getRange('C1').clearContent();
    }
  }

  const rawSheetName      = course.name;
  const configSheetName   = `${course.name} - Config`;
  const criteriaSheetName = `${course.name} - Criterios`;
  const evalSheetName     = `${course.name} - Evaluación`;
  const actaSheetName     = `${course.name} - Acta`;
  const diarioSheetName   = `${course.name} - Diario`;
  const recoverySheetName = `${course.name} - Recuperación`;
  const cardSheetName     = `${course.name} - Ficha Alumno`;

  const existingRawSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(rawSheetName);

  // 1. Fetch & parse ALL course data
  const fullCourseData = fetchCourseData(course.id, isEsoBach, notebookThreshold, existingRawSheet, course.name);
  const fullStructure = extractCurriculumStructure(fullCourseData.assignments, isEsoBach);

  // 2. Write raw assignments sheet
  const rawMatrix = buildAssignmentsMatrix(fullCourseData, existingRawSheet);
  writeAssignmentsSheet(rawMatrix, rawSheetName, fullCourseData.assignments, course.alternateLink || '');

  // 3. Sync dedicated Configuration sheet
  syncConfigSheet(fullStructure, configSheetName, isEsoBach);

  // 4. Build Compact Chronological Classroom Log ('Diario')
  buildDiarioSheet(fullCourseData, diarioSheetName, course.name);

  // 5. Filter data for the selected Evaluation Period
  const scopedData = filterCourseDataByPeriod(fullCourseData, period, ev1End, ev2End);
  const scopedStructure = extractCurriculumStructure(scopedData.assignments, isEsoBach);

  // 6. Build Criteria Breakdown sheet
  const critAvgColMap = buildCriteriaBreakdownSheet(
    scopedData.students,
    scopedData.assignments,
    scopedStructure,
    rawSheetName,
    configSheetName,
    criteriaSheetName,
    scopedData.submissionLinksMap,
    period !== PERIOD_GLOBAL
  );

  // 7. Build transparent formula-driven Evaluation sheet
  buildEvaluationSheet(
    scopedData.students,
    scopedStructure,
    criteriaSheetName,
    critAvgColMap,
    configSheetName,
    evalSheetName,
    isEsoBach
  );

  // 8. Build Executive Evaluation Minutes ('Acta') sheet
  buildActaSheet(
    scopedData.students,
    scopedStructure,
    evalSheetName,
    configSheetName,
    actaSheetName,
    course.name,
    isEsoBach,
    period
  );

  // 9. Build Actionable Recovery Plan sheet
  buildRecoverySheet(scopedData, scopedStructure, configSheetName, recoverySheetName, isEsoBach);

  // 10. Build Individual Student Report Card ('Ficha Alumno')
  buildStudentCardSheet(
    scopedData,
    scopedStructure,
    evalSheetName,
    configSheetName,
    recoverySheetName,
    cardSheetName,
    course.name,
    isEsoBach,
    period
  );

  const notebookNote = fullCourseData.notebookTasksCount > 0
    ? ` (${fullCourseData.notebookTasksCount} tareas en "${NOTEBOOK_TASK_TITLE}")`
    : '';

  SpreadsheetApp.getActiveSpreadsheet().toast(
    `Curso "${course.name}" actualizado [${period}] en modo ${isEsoBach ? 'ESO/Bach' : 'FP'}${notebookNote}.`,
    'Classroom Pro',
    5
  );
}

function extractUrlFromHyperlinkFormula(formula) {
  if (!formula) return '';
  const match = String(formula).match(/=HYPERLINK\("([^"]+)"/i);
  return match ? match[1] : '';
}

/**
 * Parses the local raw course sheet into structured courseData without calling Classroom API.
 * Tolerant to both comma and dot decimal representations.
 */
function parseLocalRawSheet(rawSheet, isEsoBach) {
  const fullRange = rawSheet.getDataRange();
  const data = fullRange.getValues();
  const displayData = fullRange.getDisplayValues();
  const formulas = fullRange.getFormulas();

  const createdDatesRow = displayData[0] || [];
  const dueDatesRow     = displayData[1] || [];
  const titlesRow       = displayData[2] || [];
  const titleFormulas   = formulas[2] || [];
  const maxPointsRow    = data[3] || [];
  const criteriaRow     = displayData[4] || [];
  const recovRow        = data[5] || [];

  const blockPrefix = isEsoBach ? 'CE' : 'RA';
  const codeValidator = /^(?:\d+[a-zA-Z]+|\d+\.\d+)$/;

  const assignments = [];
  for (let col = 2; col < titlesRow.length; col++) {
    const rawCrit = String(criteriaRow[col] || '').trim();
    const titleStr = String(titlesRow[col] || '').trim();
    const isNbItem = rawCrit === NOTEBOOK_ITEM_CRITERIA_LABEL;
    const isNbSummary = titleStr === NOTEBOOK_TASK_TITLE;
    const isValidCritList = rawCrit && rawCrit !== '-' && !isNbItem;

    const criteriaList = isValidCritList
      ? rawCrit.split(/[,;]+/).map(c => c.trim()).filter(c => codeValidator.test(c))
      : [];

    const raList = [...new Set(criteriaList.map(c => `${blockPrefix}${c.match(/^(\d+)/)[1]}`))];

    const rawMax = maxPointsRow[col];
    const parsedMax = typeof rawMax === 'number'
      ? rawMax
      : parseFloat(String(rawMax || '').replace(',', '.'));
    const maxPts = (!isNaN(parsedMax) && parsedMax > 0) ? parsedMax : null;

    const isRecoverable = recovRow[col] !== false;
    const taskLink = extractUrlFromHyperlinkFormula(titleFormulas[col]);

    assignments.push({
      id: `col_${col}`,
      cleanTitle: titleStr,
      creationDateRaw: String(createdDatesRow[col] || '-'),
      dueDateRaw: String(dueDatesRow[col] || '-'),
      maxPoints: maxPts,
      criteriaList,
      criteriaText: criteriaList.length > 0 ? criteriaList.join(', ') : (rawCrit || '-'),
      raList,
      isRecoverable,
      isNotebookItem: isNbItem,
      isNotebookSummary: isNbSummary,
      alternateLink: taskLink,
      rawColIndex: col + 1
    });
  }

  const students = [];
  const gradesMap = {};
  const submissionLinksMap = {};

  for (let r = 6; r < data.length; r++) {
    const studentId = String(data[r][0] || '').trim();
    const displayName = String(displayData[r][1] || '').trim();
    if (!studentId) continue;

    students.push({ id: studentId, displayName });
    assignments.forEach((a, idx) => {
      const colIdx = idx + 2;
      const rawVal = data[r][colIdx];
      const numVal = typeof rawVal === 'number'
        ? rawVal
        : parseFloat(String(rawVal || '').replace(',', '.'));

      gradesMap[`${a.id}_${studentId}`] = (!isNaN(numVal) && rawVal !== '' && rawVal !== '-') ? numVal : '-';

      const subUrl = extractUrlFromHyperlinkFormula(formulas[r][colIdx]);
      if (subUrl) {
        submissionLinksMap[`${a.id}_${studentId}`] = subUrl;
      }
    });
  }

  return { students, assignments, gradesMap, submissionLinksMap };
}

/**
 * Fast refresh for just the '<Course> - Ficha Alumno' sheet when switching students in cell B3.
 */
function refreshStudentCardOnly(courseBaseName, selectedStudentName) {
  const { evalMode, period, ev1End, ev2End } = getControlSettings();
  const isEsoBach = (evalMode === MODE_ESO_BACH);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(courseBaseName);
  if (!rawSheet) return;

  const fullCourseData = parseLocalRawSheet(rawSheet, isEsoBach);
  const scopedData = filterCourseDataByPeriod(fullCourseData, period, ev1End, ev2End);
  const scopedStructure = extractCurriculumStructure(scopedData.assignments, isEsoBach);

  buildStudentCardSheet(
    scopedData,
    scopedStructure,
    `${courseBaseName} - Evaluación`,
    `${courseBaseName} - Config`,
    `${courseBaseName} - Recuperación`,
    `${courseBaseName} - Ficha Alumno`,
    courseBaseName,
    isEsoBach,
    period,
    selectedStudentName
  );
}

/**
 * Recalculates Config, Criteria, Evaluation, Acta, Diario, Recovery, and Ficha Alumno directly from raw sheet.
 */
function recalculateFromRawSheet(overrideSheetName) {
  const { courseName: targetCourseName, evalMode, period, ev1End, ev2End } = getControlSettings();
  const isEsoBach = (evalMode === MODE_ESO_BACH);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let matchedSheetName = overrideSheetName;

  if (!matchedSheetName) {
    if (!targetCourseName) return;
    const allSheets = ss.getSheets().map(s => s.getName());
    matchedSheetName = allSheets.find(
      name => !name.includes(' - ') && name !== CONTROL_SHEET_NAME && name.toLowerCase().includes(targetCourseName.toLowerCase())
    );
  }

  if (!matchedSheetName) {
    SpreadsheetApp.getUi().alert(`Primero ejecuta "Importar y calcular evaluación" para "${targetCourseName}".`);
    return;
  }

  const rawSheet = ss.getSheetByName(matchedSheetName);
  if (!rawSheet) return;

  const fullCourseData = parseLocalRawSheet(rawSheet, isEsoBach);
  const fullStructure = extractCurriculumStructure(fullCourseData.assignments, isEsoBach);

  const configSheetName   = `${matchedSheetName} - Config`;
  const criteriaSheetName = `${matchedSheetName} - Criterios`;
  const evalSheetName     = `${matchedSheetName} - Evaluación`;
  const actaSheetName     = `${matchedSheetName} - Acta`;
  const diarioSheetName   = `${matchedSheetName} - Diario`;
  const recoverySheetName = `${matchedSheetName} - Recuperación`;
  const cardSheetName     = `${matchedSheetName} - Ficha Alumno`;

  syncConfigSheet(fullStructure, configSheetName, isEsoBach);
  buildDiarioSheet(fullCourseData, diarioSheetName, matchedSheetName);

  const scopedData = filterCourseDataByPeriod(fullCourseData, period, ev1End, ev2End);
  const scopedStructure = extractCurriculumStructure(scopedData.assignments, isEsoBach);

  const critAvgColMap = buildCriteriaBreakdownSheet(
    scopedData.students,
    scopedData.assignments,
    scopedStructure,
    matchedSheetName,
    configSheetName,
    criteriaSheetName,
    scopedData.submissionLinksMap,
    period !== PERIOD_GLOBAL
  );

  buildEvaluationSheet(
    scopedData.students,
    scopedStructure,
    criteriaSheetName,
    critAvgColMap,
    configSheetName,
    evalSheetName,
    isEsoBach
  );

  buildActaSheet(
    scopedData.students,
    scopedStructure,
    evalSheetName,
    configSheetName,
    actaSheetName,
    matchedSheetName,
    isEsoBach,
    period
  );

  buildRecoverySheet(
    scopedData,
    scopedStructure,
    configSheetName,
    recoverySheetName,
    isEsoBach
  );

  buildStudentCardSheet(
    scopedData,
    scopedStructure,
    evalSheetName,
    configSheetName,
    recoverySheetName,
    cardSheetName,
    matchedSheetName,
    isEsoBach,
    period
  );

  ss.toast(`"${matchedSheetName}" recalculado para [${period}].`, 'Classroom Pro', 4);
}

/**
 * Builds the interactive Individual Student Report Card ('<Course> - Ficha Alumno')
 * including RA/CE breakdown, Seneca-ready Criteria grades, tasks grouped by RA/CE, and recovery plan.
 */
function buildStudentCardSheet(
  courseData,
  structure,
  evalSheetName,
  configSheetName,
  recoverySheetName,
  cardSheetName,
  courseName,
  isEsoBach = false,
  period = PERIOD_GLOBAL,
  overrideStudentName = ''
) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(cardSheetName);

  let selectedStudentName = overrideStudentName;
  if (!selectedStudentName && sheet && sheet.getLastRow() >= 3) {
    selectedStudentName = String(sheet.getRange('B3').getDisplayValue() || '').trim();
  }

  if (!sheet) {
    sheet = ss.insertSheet(cardSheetName);
  }
  sheet.clear();

  const { students, assignments, gradesMap, submissionLinksMap = {} } = courseData;
  if (!students || students.length === 0) {
    sheet.getRange('A1').setValue('No hay alumnado matriculado en este curso.');
    return;
  }

  // Read RA/CE descriptions from Config sheet for clean group subheaders
  const configSheet = ss.getSheetByName(configSheetName);
  const raDescriptions = {};
  if (configSheet && configSheet.getLastRow() > 1) {
    const cfgDisplay = configSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < cfgDisplay.length; i++) {
      const raCode = String(cfgDisplay[i][5] || '').trim();
      const raDesc = String(cfgDisplay[i][6] || '').trim();
      if (raCode && !raCode.startsWith('TOTAL') && raDesc) {
        raDescriptions[raCode] = raDesc;
      }
    }
  }

  const studentNames = students.map(s => s.displayName);
  let targetStudent = students.find(s => s.displayName === selectedStudentName) || students[0];
  const studentIdx = students.findIndex(s => s.id === targetStudent.id);
  const evalRowNum = studentIdx + 5;

  const allCriteria = structure.flatMap(s => s.criteria);
  const allRAs = structure.map(s => s.ra);
  const firstRaEvalCol = 3 + allCriteria.length;
  const finalEvalColLet = colToLetter(firstRaEvalCol + allRAs.length);
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');

  // --- 1. HEADER & STUDENT DROPDOWN ---
  sheet.getRange('A1:F1').merge()
    .setValue(`INFORME INDIVIDUAL DE EVALUACIÓN — ${courseName.toUpperCase()}`)
    .setFontWeight('bold').setFontSize(13).setFontColor('#ffffff')
    .setBackground('#1a73e8').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);

  sheet.getRange('A2:F2').merge()
    .setValue(`Periodo: ${period}   |   Sistema: ${isEsoBach ? MODE_ESO_BACH : MODE_FP}   |   Fecha: ${todayStr}`)
    .setFontSize(9).setFontColor('#3c4043').setBackground('#e8f0fe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 22);

  sheet.getRange('A3').setValue('ALUMNO/A:')
    .setFontWeight('bold').setBackground('#f1f3f4').setFontColor('#202124').setVerticalAlignment('middle');

  const studentDropdownCell = sheet.getRange('B3:F3');
  studentDropdownCell.merge();
  const dropdownRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(studentNames, true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange('B3')
    .setValue(targetStudent.displayName)
    .setDataValidation(dropdownRule)
    .setFontWeight('bold').setFontSize(11).setFontColor('#1a73e8')
    .setBackground('#fff8e1').setVerticalAlignment('middle');
  studentDropdownCell.setBorder(true, true, true, true, false, false, '#f9ab00', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(3, 28);

  // --- 2. KPI SUMMARY STRIP (Rows 5-6) ---
  const evaluableTasks = assignments.filter(a => !a.isNotebookItem && typeof a.maxPoints === 'number' && a.maxPoints > 0);
  let submittedCount = 0;
  let zeroCount = 0;
  let exemptCount = 0;

  evaluableTasks.forEach(a => {
    const g = gradesMap[`${a.id}_${targetStudent.id}`];
    if (typeof g === 'number') {
      if (g === 0) zeroCount++;
      else submittedCount++;
    } else {
      exemptCount++;
    }
  });

  const kpiHeaders = [
    'Nota Exacta',
    'Nota Boletín',
    'Estado Evaluación',
    'Tareas Entregadas',
    'Sin Entregar (0)',
    'Exentas / Pend. (-)'
  ];
  sheet.getRange(5, 1, 1, 6).setValues([kpiHeaders])
    .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center')
    .setBackground('#e8eaed').setFontColor('#202124');

  const exactFormula = allCriteria.length > 0 ? `='${evalSheetName}'!${finalEvalColLet}${evalRowNum}` : '"-"';
  const boletinFormula = `=IF(ISNUMBER(A6); ROUND(A6; 0); "-")`;
  const statusFormula = `=IF(NOT(ISNUMBER(A6)); "SIN EVALUAR"; IF(A6>=5; "APROBADO"; "SUSPENSO"))`;

  sheet.getRange(6, 1, 1, 6).setValues([[
    exactFormula,
    boletinFormula,
    statusFormula,
    submittedCount,
    zeroCount,
    exemptCount
  ]])
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange('A6').setNumberFormat('0.00');
  sheet.getRange('B6').setNumberFormat('0');
  sheet.setRowHeight(6, 28);

  // --- 3. RA / CE BREAKDOWN TABLE ---
  let currentRow = 8;
  sheet.getRange(currentRow, 1, 1, 6).merge()
    .setValue(isEsoBach ? '1. CALIFICACIÓN POR COMPETENCIAS ESPECÍFICAS' : '1. CALIFICACIÓN POR RESULTADOS DE APRENDIZAJE (RA)')
    .setFontWeight('bold').setFontSize(10).setFontColor('#137333').setBackground('#e6f4ea');
  currentRow++;

  const raHeaders = [
    isEsoBach ? 'CE' : 'RA',
    isEsoBach ? 'Descripción de la Competencia Específica' : 'Descripción del Resultado de Aprendizaje',
    'Peso',
    'Nota (0-10)',
    'Estado',
    'Observación'
  ];
  sheet.getRange(currentRow, 1, 1, 6).setValues([raHeaders])
    .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center')
    .setBackground('#f1f3f4').setFontColor('#202124');
  currentRow++;

  const raStartRow = currentRow;
  if (allRAs.length > 0) {
    const raRows = allRAs.map((ra, rIdx) => {
      const evalColLet = colToLetter(firstRaEvalCol + rIdx);
      const rSheet = raStartRow + rIdx;
      return [
        ra,
        `=IFERROR(INDEX('${configSheetName}'!$G:$G; MATCH(A${rSheet}; '${configSheetName}'!$F:$F; 0)); "-")`,
        `=IFERROR(INDEX('${configSheetName}'!$H:$H; MATCH(A${rSheet}; '${configSheetName}'!$F:$F; 0)); 0)`,
        `='${evalSheetName}'!${evalColLet}${evalRowNum}`,
        `=IF(NOT(ISNUMBER(D${rSheet})); "Sin evaluar"; IF(D${rSheet}>=5; "SUPERADO"; "PENDIENTE"))`,
        `=IF(NOT(ISNUMBER(D${rSheet})); "Pendiente de actividades"; IF(D${rSheet}>=5; "Objetivos alcanzados"; "Requiere recuperación"))`
      ];
    });

    sheet.getRange(raStartRow, 1, raRows.length, 1).setNumberFormat('@STRING@');
    sheet.getRange(raStartRow, 1, raRows.length, 6).setValues(raRows)
      .setFontSize(9).setVerticalAlignment('middle');
    sheet.getRange(raStartRow, 1, raRows.length, 1).setHorizontalAlignment('center').setFontWeight('bold');
    sheet.getRange(raStartRow, 2, raRows.length, 1).setWrap(true);
    sheet.getRange(raStartRow, 3, raRows.length, 1).setHorizontalAlignment('center').setNumberFormat('0%');
    sheet.getRange(raStartRow, 4, raRows.length, 1).setHorizontalAlignment('center').setNumberFormat('0.00').setFontWeight('bold');
    sheet.getRange(raStartRow, 5, raRows.length, 1).setHorizontalAlignment('center').setFontWeight('bold');
    sheet.getRange(raStartRow, 6, raRows.length, 1).setHorizontalAlignment('center').setFontSize(8.5).setFontColor('#5f6368');

    sheet.getRange(raStartRow - 1, 1, raRows.length + 1, 6)
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

    currentRow += raRows.length + 1;
  } else {
    sheet.getRange(currentRow, 1, 1, 6).merge().setValue('No hay bloques evaluados en este periodo.');
    currentRow += 2;
  }

  // --- 4. SENECA-READY CRITERIA BREAKDOWN TABLE ---
  sheet.getRange(currentRow, 1, 1, 6).merge()
    .setValue('2. CALIFICACIÓN POR CRITERIO DE EVALUACIÓN (SÉNECA)')
    .setFontWeight('bold').setFontSize(10).setFontColor('#7627bb').setBackground('#f3e8fd');
  currentRow++;

  const critHeaders = [
    'Criterio',
    'Descripción del Criterio de Evaluación',
    isEsoBach ? 'Peso Curso' : 'Peso en RA',
    'Nota Exacta',
    'Nota Séneca',
    'Estado'
  ];
  sheet.getRange(currentRow, 1, 1, 6).setValues([critHeaders])
    .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center')
    .setBackground('#f1f3f4').setFontColor('#202124');
  currentRow++;

  const critStartRow = currentRow;
  if (allCriteria.length > 0) {
    const critRows = allCriteria.map((crit, cIdx) => {
      const evalCritColLet = colToLetter(3 + cIdx);
      const rSheet = critStartRow + cIdx;
      return [
        crit,
        `=IFERROR(INDEX('${configSheetName}'!$C:$C; MATCH(A${rSheet}; '${configSheetName}'!$B:$B; 0)); "-")`,
        `=IFERROR(INDEX('${configSheetName}'!$D:$D; MATCH(A${rSheet}; '${configSheetName}'!$B:$B; 0)); 0)`,
        `='${evalSheetName}'!${evalCritColLet}${evalRowNum}`,
        `=IF(ISNUMBER(D${rSheet}); ROUND(D${rSheet}; 0); "-")`,
        `=IF(NOT(ISNUMBER(D${rSheet})); "Sin evaluar"; IF(D${rSheet}>=5; "SUPERADO"; "PENDIENTE"))`
      ];
    });

    sheet.getRange(critStartRow, 1, critRows.length, 1).setNumberFormat('@STRING@');
    sheet.getRange(critStartRow, 1, critRows.length, 6).setValues(critRows)
      .setFontSize(9).setVerticalAlignment('middle');
    sheet.getRange(critStartRow, 1, critRows.length, 1).setHorizontalAlignment('center').setFontWeight('bold');
    sheet.getRange(critStartRow, 2, critRows.length, 1).setWrap(true);
    sheet.getRange(critStartRow, 3, critRows.length, 1).setHorizontalAlignment('center').setNumberFormat('0%');
    sheet.getRange(critStartRow, 4, critRows.length, 1).setHorizontalAlignment('center').setNumberFormat('0.00').setFontWeight('bold');
    sheet.getRange(critStartRow, 5, critRows.length, 1).setHorizontalAlignment('center').setNumberFormat('0').setFontWeight('bold');
    sheet.getRange(critStartRow, 6, critRows.length, 1).setHorizontalAlignment('center').setFontWeight('bold');

    sheet.getRange(critStartRow - 1, 1, critRows.length + 1, 6)
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

    currentRow += critRows.length + 1;
  } else {
    sheet.getRange(currentRow, 1, 1, 6).merge().setValue('No hay criterios evaluados en este periodo.');
    currentRow += 2;
  }

  // --- 5. DETAILED TASK LOG GROUPED BY RA / CE ---
  sheet.getRange(currentRow, 1, 1, 6).merge()
    .setValue(
      isEsoBach
        ? '3. DETALLE DE ACTIVIDADES AGRUPADAS POR COMPETENCIA ESPECÍFICA'
        : '3. DETALLE DE ACTIVIDADES AGRUPADAS POR RESULTADO DE APRENDIZAJE (RA)'
    )
    .setFontWeight('bold').setFontSize(10).setFontColor('#1a73e8').setBackground('#e8f0fe');
  currentRow++;

  const taskHeaders = [
    'Fecha Entr.',
    'Actividad / Tarea (Clic para abrir en Classroom)',
    'Criterios',
    'Nota / Máx.',
    'Nota (0-10)',
    'Estado Entrega'
  ];
  sheet.getRange(currentRow, 1, 1, 6).setValues([taskHeaders])
    .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center')
    .setBackground('#f1f3f4').setFontColor('#202124');
  currentRow++;

  const taskTableHeaderRow = currentRow - 1;
  const taskScoreCells = [];
  const visibleTasks = assignments.filter(a => !a.isNotebookItem);

  const formatTaskRow = (a, filterCriteriaForRa = null) => {
    const dueStr = a.dueDateRaw || formatDueDate(a.dueDate);
    const subLink = submissionLinksMap[`${a.id}_${targetStudent.id}`] || a.alternateLink || '';
    const linkedTitle = subLink
      ? `=HYPERLINK("${subLink}"; "${a.cleanTitle.replace(/"/g, '""')}")`
      : a.cleanTitle;

    const rawG = gradesMap[`${a.id}_${targetStudent.id}`];
    const maxPts = typeof a.maxPoints === 'number' && a.maxPoints > 0 ? a.maxPoints : null;

    let rawRatioStr = '-';
    let normScore = '-';
    let deliveryStatus = 'Exenta / Pendiente';

    if (typeof rawG === 'number') {
      rawRatioStr = maxPts
        ? `${toSpanishFormulaNumber(rawG)} / ${toSpanishFormulaNumber(maxPts)}`
        : toSpanishFormulaNumber(rawG);
      if (maxPts) {
        normScore = Number(((rawG / maxPts) * 10).toFixed(2));
      }
      if (rawG === 0) {
        deliveryStatus = 'No entregada (0)';
      } else if (typeof normScore === 'number' && normScore >= 5) {
        deliveryStatus = 'Entregada · Superada';
      } else {
        deliveryStatus = 'Entregada · Mejorable';
      }
    }

    let critDisplay = a.criteriaText || '-';
    if (filterCriteriaForRa && a.criteriaList.length > 0) {
      const raCrits = a.criteriaList.filter(c => filterCriteriaForRa.includes(c));
      if (raCrits.length > 0 && raCrits.length < a.criteriaList.length) {
        critDisplay = `${raCrits.join(', ')} (de ${a.criteriaText})`;
      }
    }

    return [
      dueStr,
      linkedTitle,
      critDisplay,
      rawRatioStr,
      normScore,
      deliveryStatus
    ];
  };

  if (visibleTasks.length > 0) {
    let totalRenderedTaskRows = 0;

    // Group 1..N: One section per RA / CE
    structure.forEach(item => {
      const raTasks = visibleTasks.filter(a => a.raList && a.raList.includes(item.ra));
      if (raTasks.length === 0) return;

      const raTitle = raDescriptions[item.ra]
        ? `${item.ra} — ${raDescriptions[item.ra]}`
        : item.ra;

      sheet.getRange(currentRow, 1, 1, 6).merge()
        .setValue(`▸ ${raTitle}`)
        .setFontWeight('bold').setFontSize(9).setFontColor('#174ea6')
        .setBackground('#d2e3fc').setVerticalAlignment('middle');
      sheet.setRowHeight(currentRow, 22);
      currentRow++;
      totalRenderedTaskRows++;

      const rowsForRa = raTasks.map(a => formatTaskRow(a, item.criteria));
      sheet.getRange(currentRow, 3, rowsForRa.length, 2).setNumberFormat('@STRING@');
      sheet.getRange(currentRow, 1, rowsForRa.length, 6).setValues(rowsForRa)
        .setFontSize(9).setVerticalAlignment('middle');
      sheet.getRange(currentRow, 1, rowsForRa.length, 1).setHorizontalAlignment('center').setFontSize(8.5).setFontColor('#5f6368');
      sheet.getRange(currentRow, 2, rowsForRa.length, 1).setWrap(true).setFontWeight('bold');
      sheet.getRange(currentRow, 3, rowsForRa.length, 2).setHorizontalAlignment('center').setFontSize(8.5);
      sheet.getRange(currentRow, 5, rowsForRa.length, 1).setHorizontalAlignment('center').setNumberFormat('0.00').setFontWeight('bold');
      sheet.getRange(currentRow, 6, rowsForRa.length, 1).setHorizontalAlignment('center').setFontSize(8.5);

      taskScoreCells.push(sheet.getRange(currentRow, 5, rowsForRa.length, 1));
      currentRow += rowsForRa.length;
      totalRenderedTaskRows += rowsForRa.length;
    });

    // Optional final group: Activities without RA/criteria assigned
    const unassignedTasks = visibleTasks.filter(a => !a.raList || a.raList.length === 0);
    if (unassignedTasks.length > 0) {
      sheet.getRange(currentRow, 1, 1, 6).merge()
        .setValue(isEsoBach ? '▸ Otras actividades sin CE asignada' : '▸ Otras actividades sin RA asignado')
        .setFontWeight('bold').setFontSize(9).setFontColor('#5f6368')
        .setBackground('#e8eaed').setVerticalAlignment('middle');
      sheet.setRowHeight(currentRow, 22);
      currentRow++;
      totalRenderedTaskRows++;

      const rowsUnassigned = unassignedTasks.map(a => formatTaskRow(a));
      sheet.getRange(currentRow, 3, rowsUnassigned.length, 2).setNumberFormat('@STRING@');
      sheet.getRange(currentRow, 1, rowsUnassigned.length, 6).setValues(rowsUnassigned)
        .setFontSize(9).setVerticalAlignment('middle');
      sheet.getRange(currentRow, 1, rowsUnassigned.length, 1).setHorizontalAlignment('center').setFontSize(8.5).setFontColor('#5f6368');
      sheet.getRange(currentRow, 2, rowsUnassigned.length, 1).setWrap(true).setFontWeight('bold');
      sheet.getRange(currentRow, 3, rowsUnassigned.length, 2).setHorizontalAlignment('center').setFontSize(8.5);
      sheet.getRange(currentRow, 5, rowsUnassigned.length, 1).setHorizontalAlignment('center').setNumberFormat('0.00').setFontWeight('bold');
      sheet.getRange(currentRow, 6, rowsUnassigned.length, 1).setHorizontalAlignment('center').setFontSize(8.5);

      taskScoreCells.push(sheet.getRange(currentRow, 5, rowsUnassigned.length, 1));
      currentRow += rowsUnassigned.length;
      totalRenderedTaskRows += rowsUnassigned.length;
    }

    sheet.getRange(taskTableHeaderRow, 1, totalRenderedTaskRows + 1, 6)
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

    currentRow++;
  } else {
    sheet.getRange(currentRow, 1, 1, 6).merge().setValue('No hay actividades registradas en este periodo.');
    currentRow += 2;
  }

  // --- 6. PERSONALIZED RECOVERY PLAN (Pulled from '<Course> - Recuperación') ---
  const recovSheet = ss.getSheetByName(recoverySheetName);
  const studentRecovRows = [];
  if (recovSheet && recovSheet.getLastRow() > 1) {
    const recovData = recovSheet.getDataRange().getValues();
    const recovFormulas = recovSheet.getDataRange().getFormulas();
    for (let r = 1; r < recovData.length; r++) {
      if (String(recovData[r][0] || '').trim() === targetStudent.displayName) {
        const task1Val = recovFormulas[r][4] || recovData[r][4];
        const task2Val = recovFormulas[r][7] || recovData[r][7];
        studentRecovRows.push([
          recovData[r][1],
          recovData[r][2],
          recovData[r][3],
          task1Val,
          recovData[r][6],
          task2Val !== '-' ? `${task2Val} (${recovData[r][9]})` : '-'
        ]);
      }
    }
  }

  if (studentRecovRows.length > 0) {
    sheet.getRange(currentRow, 1, 1, 6).merge()
      .setValue('4. PLAN PERSONALIZADO DE RECUPERACIÓN RECOMENDADO')
      .setFontWeight('bold').setFontSize(10).setFontColor('#c5221f').setBackground('#fce8e6');
    currentRow++;

    const recHeaders = [
      isEsoBach ? 'Ámbito' : 'RA Pendiente',
      'Nota Actual',
      'Faltan (para 5)',
      'Tarea Prioritaria #1',
      'Subida Est. #1',
      'Alternativa #2 (Subida)'
    ];
    sheet.getRange(currentRow, 1, 1, 6).setValues([recHeaders])
      .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center')
      .setBackground('#f1f3f4').setFontColor('#202124');
    currentRow++;

    sheet.getRange(currentRow, 1, studentRecovRows.length, 6).setValues(studentRecovRows)
      .setFontSize(9).setVerticalAlignment('middle');
    sheet.getRange(currentRow, 1, studentRecovRows.length, 1).setWrap(true).setFontWeight('bold');
    sheet.getRange(currentRow, 2, studentRecovRows.length, 2).setHorizontalAlignment('center').setNumberFormat('0.00');
    sheet.getRange(currentRow, 4, studentRecovRows.length, 1).setWrap(true).setFontWeight('bold');
    sheet.getRange(currentRow, 5, studentRecovRows.length, 1).setHorizontalAlignment('center').setFontWeight('bold').setFontColor('#137333').setBackground('#e6f4ea');
    sheet.getRange(currentRow, 6, studentRecovRows.length, 1).setWrap(true).setFontSize(8.5);

    sheet.getRange(currentRow - 1, 1, studentRecovRows.length + 1, 6)
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  }

  // --- CONDITIONAL FORMATTING FOR GRADES & STATUS ---
  const cfRules = [];
  const gradeCells = [sheet.getRange('A6:B6'), ...taskScoreCells];
  if (allRAs.length > 0) gradeCells.push(sheet.getRange(raStartRow, 4, allRAs.length, 1));
  if (allCriteria.length > 0) gradeCells.push(sheet.getRange(critStartRow, 4, allCriteria.length, 2));

  gradeCells.forEach(rng => {
    cfRules.push(
      SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(4.5).setBackground('#fce8e6').setFontColor('#c5221f').setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(4.5, 4.9999).setBackground('#fef7e0').setFontColor('#b06000').setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(5).setBackground('#e6f4ea').setFontColor('#137333').setRanges([rng]).build()
    );
  });

  const statusCells = [sheet.getRange('C6')];
  if (allRAs.length > 0) statusCells.push(sheet.getRange(raStartRow, 5, allRAs.length, 1));
  if (allCriteria.length > 0) statusCells.push(sheet.getRange(critStartRow, 6, allCriteria.length, 1));
  statusCells.forEach(rng => {
    cfRules.push(
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('APROBADO').setBackground('#e6f4ea').setFontColor('#137333').setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('SUPERADO').setBackground('#e6f4ea').setFontColor('#137333').setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('SUSPENSO').setBackground('#fce8e6').setFontColor('#c5221f').setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PENDIENTE').setBackground('#fce8e6').setFontColor('#c5221f').setRanges([rng]).build()
    );
  });
  sheet.setConditionalFormatRules(cfRules);

  // Clean A4-friendly column widths (~760px total width)
  const colWidths = [88, 250, 95, 90, 95, 145];
  colWidths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w));
}

/**
 * Exports all students' individual report cards to individual PDF files inside a dedicated Google Drive folder.
 */
function exportAllStudentCardsToPdf() {
  const { courseName: targetCourseName, evalMode, period, ev1End, ev2End } = getControlSettings();
  if (!targetCourseName) return;

  const isEsoBach = (evalMode === MODE_ESO_BACH);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const allSheets = ss.getSheets().map(s => s.getName());
  const matchedSheetName = allSheets.find(
    name => !name.includes(' - ') && name !== CONTROL_SHEET_NAME && name.toLowerCase().includes(targetCourseName.toLowerCase())
  );

  if (!matchedSheetName) {
    SpreadsheetApp.getUi().alert(`Primero ejecuta "Importar y calcular evaluación" para "${targetCourseName}".`);
    return;
  }

  const rawSheet = ss.getSheetByName(matchedSheetName);
  const fullCourseData = parseLocalRawSheet(rawSheet, isEsoBach);
  const scopedData = filterCourseDataByPeriod(fullCourseData, period, ev1End, ev2End);
  const scopedStructure = extractCurriculumStructure(scopedData.assignments, isEsoBach);

  const students = scopedData.students;
  if (!students || students.length === 0) {
    SpreadsheetApp.getUi().alert('No hay alumnos para exportar.');
    return;
  }

  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'Exportar Fichas Individuales a PDF',
    `Se generarán ${students.length} archivos PDF (uno por cada alumno de "${matchedSheetName}" en [${period}]) dentro de una carpeta en tu Google Drive.\n\n¿Deseas continuar?`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const cardSheetName = `${matchedSheetName} - Ficha Alumno`;
  const evalSheetName = `${matchedSheetName} - Evaluación`;
  const configSheetName = `${matchedSheetName} - Config`;
  const recoverySheetName = `${matchedSheetName} - Recuperación`;

  const folderName = `Fichas Evaluación - ${matchedSheetName} [${period}]`;
  const existingFolders = DriveApp.getFoldersByName(folderName);
  const folder = existingFolders.hasNext() ? existingFolders.next() : DriveApp.createFolder(folderName);

  const ssId = ss.getId();
  const token = ScriptApp.getOAuthToken();

  students.forEach((student, idx) => {
    ss.toast(`Generando PDF (${idx + 1}/${students.length}): ${student.displayName}...`, 'Exportación PDF', 3);

    buildStudentCardSheet(
      scopedData,
      scopedStructure,
      evalSheetName,
      configSheetName,
      recoverySheetName,
      cardSheetName,
      matchedSheetName,
      isEsoBach,
      period,
      student.displayName
    );
    SpreadsheetApp.flush();

    const cardSheet = ss.getSheetByName(cardSheetName);
    const gid = cardSheet.getSheetId();

    const exportUrl = `https://docs.google.com/spreadsheets/d/${ssId}/export?` +
      `format=pdf&size=A4&portrait=true&fitw=true&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&gid=${gid}`;

    const response = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: `Bearer ${token}` }
    });

    const safeFileName = `Ficha_${student.displayName.replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ_-]+/g, '_')}.pdf`;
    const blob = response.getBlob().setName(safeFileName);

    const oldFiles = folder.getFilesByName(safeFileName);
    while (oldFiles.hasNext()) {
      oldFiles.next().setTrashed(true);
    }
    folder.createFile(blob);

    Utilities.sleep(600);
  });

  ui.alert(
    '¡Exportación PDF Completada!',
    `Se han generado ${students.length} fichas individuales en la carpeta de Google Drive:\n\n📁 "${folderName}"\n🔗 ${folder.getUrl()}`,
    ui.ButtonSet.OK
  );
}

function getControlSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONTROL_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONTROL_SHEET_NAME, 0);
    setupControlSheetLayout(sheet);
    sheet.getRange('B1').setValue(DEFAULT_COURSE_NAME);
    sheet.getRange('B2').setValue(MODE_FP);
    sheet.getRange('B3').setValue(NOTEBOOK_MAX_POINTS_THRESHOLD);
    sheet.getRange('B4').setValue(PERIOD_GLOBAL);
  } else {
    setupControlSheetLayout(sheet);
  }

  const courseName = String(sheet.getRange('B1').getValue() || '').trim();
  const evalMode = String(sheet.getRange('B2').getValue() || MODE_FP).trim();

  const rawThreshold = sheet.getRange('B3').getValue();
  const notebookThreshold = (typeof rawThreshold === 'number' && !isNaN(rawThreshold) && rawThreshold >= 0)
    ? rawThreshold
    : NOTEBOOK_MAX_POINTS_THRESHOLD;

  const period = String(sheet.getRange('B4').getValue() || PERIOD_GLOBAL).trim();
  const ev1End = parseSpanishDate(sheet.getRange('E1').getDisplayValue() || sheet.getRange('E1').getValue());
  const ev2End = parseSpanishDate(sheet.getRange('E2').getDisplayValue() || sheet.getRange('E2').getValue());

  if (!courseName) {
    SpreadsheetApp.getUi().alert(
      `Selecciona o escribe el nombre de tu curso de Classroom en la celda B1 de la pestaña "${CONTROL_SHEET_NAME}" y vuelve a ejecutar.`
    );
    return { courseName: null, evalMode, notebookThreshold, period, ev1End, ev2End };
  }

  return { courseName, evalMode, notebookThreshold, period, ev1End, ev2End };
}

function setupControlSheetLayout(sheet) {
  sheet.getRange('A1')
    .setValue('Curso Objetivo:')
    .setFontWeight('bold')
    .setBackground('#e8eaed')
    .setFontColor('#202124');

  sheet.getRange('B1')
    .setFontWeight('bold')
    .setBackground('#fff8e1')
    .setBorder(true, true, true, true, false, false, '#f9ab00', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange('A2')
    .setValue('Sistema Evaluación:')
    .setFontWeight('bold')
    .setBackground('#e8eaed')
    .setFontColor('#202124');

  const modeCell = sheet.getRange('B2');
  const modeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([MODE_FP, MODE_ESO_BACH], true)
    .setAllowInvalid(false)
    .build();

  modeCell
    .setDataValidation(modeRule)
    .setFontWeight('bold')
    .setBackground('#e8f0fe')
    .setFontColor('#1a73e8')
    .setBorder(true, true, true, true, false, false, '#1a73e8', SpreadsheetApp.BorderStyle.SOLID);

  if (!String(modeCell.getValue() || '').trim()) {
    modeCell.setValue(MODE_FP);
  }

  sheet.getRange('A3')
    .setValue('Umbral Cuaderno (< pts):')
    .setFontWeight('bold')
    .setBackground('#e8eaed')
    .setFontColor('#202124');

  const thresholdCell = sheet.getRange('B3');
  thresholdCell
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setNumberFormat('0.##')
    .setBackground('#f3e8fd')
    .setFontColor('#7627bb')
    .setBorder(true, true, true, true, false, false, '#7627bb', SpreadsheetApp.BorderStyle.SOLID);

  if (thresholdCell.getValue() === '' || thresholdCell.getValue() === null) {
    thresholdCell.setValue(NOTEBOOK_MAX_POINTS_THRESHOLD);
  }

  sheet.getRange('A4')
    .setValue('Periodo a Evaluar:')
    .setFontWeight('bold')
    .setBackground('#e8eaed')
    .setFontColor('#202124');

  const periodCell = sheet.getRange('B4');
  const periodRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([PERIOD_GLOBAL, PERIOD_EV1, PERIOD_EV2_ONLY, PERIOD_EV2_ACUM, PERIOD_EV3_ONLY], true)
    .setAllowInvalid(false)
    .build();

  periodCell
    .setDataValidation(periodRule)
    .setFontWeight('bold')
    .setBackground('#e6f4ea')
    .setFontColor('#137333')
    .setBorder(true, true, true, true, false, false, '#137333', SpreadsheetApp.BorderStyle.SOLID);

  if (!String(periodCell.getValue() || '').trim()) {
    periodCell.setValue(PERIOD_GLOBAL);
  }

  sheet.getRange('D1')
    .setValue('Fin 1ª Evaluación:')
    .setFontWeight('bold')
    .setBackground('#e8eaed')
    .setFontColor('#202124');

  const ev1Cell = sheet.getRange('E1');
  ev1Cell
    .setNumberFormat('dd/mm/yyyy')
    .setHorizontalAlignment('center')
    .setFontWeight('bold')
    .setBackground('#f8f9fa')
    .setBorder(true, true, true, true, false, false, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  if (!ev1Cell.getValue()) {
    ev1Cell.setValue(new Date(2026, 11, 20));
  }

  sheet.getRange('D2')
    .setValue('Fin 2ª Evaluación:')
    .setFontWeight('bold')
    .setBackground('#e8eaed')
    .setFontColor('#202124');

  const ev2Cell = sheet.getRange('E2');
  ev2Cell
    .setNumberFormat('dd/mm/yyyy')
    .setHorizontalAlignment('center')
    .setFontWeight('bold')
    .setBackground('#f8f9fa')
    .setBorder(true, true, true, true, false, false, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  if (!ev2Cell.getValue()) {
    ev2Cell.setValue(new Date(2027, 2, 26));
  }

  sheet.getRange('A5:E5').clearContent();

  sheet.getRange('A6:E6')
    .setValues([['REGLAS DE CÁLCULO Y AUDITORÍA', 'Comportamiento en el cuaderno de evaluación', '', '', '']])
    .setFontWeight('bold')
    .setBackground('#1a73e8')
    .setFontColor('#ffffff');

  const rulesTable = [
    ['Calificación numérica (incluido 0)', 'Sí computa. Un "0" indica tarea no entregada o suspensa y promedia como 0,00 en sus criterios.'],
    ['Guion "-" (sin calificar)', 'No computa. Indica actividad exenta o pendiente de corregir; se excluye del promedio y del denominador.'],
    ['Criterios o RA sin evaluar ("-")', 'Su peso se redistribuye proporcionalmente entre los criterios/RA que sí tienen notas numéricas.'],
    ['Filtro por Trimestres (B4 / E1:E2)', 'Filtra Criterios, Evaluación, Acta, Recuperación y Fichas según Fecha de Entrega (o Creación).'],
    ['Cuaderno de clase', 'Agrupa tareas sin criterio con puntuación < umbral (B3) y ≥1 alumno calificado. Escribe sus criterios en la fila 5.'],
    ['Celdas en rojo (Hoja del curso)', 'Alerta de auditoría: la nota importada de Classroom supera la puntuación máxima (Max Points) de la tarea.']
  ];

  const rulesRange = sheet.getRange(7, 1, rulesTable.length, 2);
  rulesRange.setValues(rulesTable)
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setFontSize(9)
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(7, 1, rulesTable.length, 1)
    .setFontWeight('bold')
    .setBackground('#f8f9fa')
    .setFontColor('#202124');

  sheet.getRange(7, 2, rulesTable.length, 1)
    .setBackground('#ffffff')
    .setFontColor('#3c4043');

  sheet.setColumnWidth(1, 210);
  sheet.setColumnWidth(2, 480);
  sheet.setColumnWidth(4, 155);
  sheet.setColumnWidth(5, 115);
  sheet.autoResizeRows(6, rulesTable.length + 1);
}

function fetchAllPages(apiFn, itemsKey, baseParams = {}) {
  const allItems = [];
  let pageToken = null;

  do {
    const params = { ...baseParams, pageSize: 100 };
    if (pageToken) {
      params.pageToken = pageToken;
    }

    const response = apiFn(params);
    if (response && response[itemsKey]) {
      allItems.push(...response[itemsKey]);
    }
    pageToken = response ? response.nextPageToken : null;
  } while (pageToken);

  return allItems;
}

function refreshCourseDropdown() {
  const courses = fetchAllPages(
    params => Classroom.Courses.list(params),
    'courses',
    { teacherId: 'me', courseStates: ['ACTIVE'] }
  );

  if (courses.length === 0) {
    SpreadsheetApp.getUi().alert('No se encontraron cursos activos en tu cuenta de Google Classroom.');
    return;
  }

  updateDropdownWithCourses(courses);
  SpreadsheetApp.getActiveSpreadsheet().toast(
    `Lista actualizada: ${courses.length} cursos disponibles en Control!B1.`,
    'Classroom Pro',
    4
  );
}

function updateDropdownWithCourses(courses) {
  if (!courses || courses.length === 0) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONTROL_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONTROL_SHEET_NAME, 0);
  }
  setupControlSheetLayout(sheet);

  const courseNames = courses
    .map(c => c.name)
    .sort((a, b) => a.localeCompare(b));

  const selectorCell = sheet.getRange('B1');
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(courseNames, true)
    .setAllowInvalid(true)
    .build();

  selectorCell.setDataValidation(rule);

  const currentVal = String(selectorCell.getValue() || '').trim();
  if (!currentVal) {
    const defaultMatch = courseNames.find(n => n.toLowerCase().includes(DEFAULT_COURSE_NAME.toLowerCase()));
    const initialCourse = defaultMatch || courseNames[0];
    selectorCell.setValue(initialCourse);
    sheet.getRange('B2').setValue(detectEvaluationMode(initialCourse));
  }
}

function formatDueDate(dueDateObj) {
  if (!dueDateObj || !dueDateObj.year) return '-';
  return `${String(dueDateObj.day).padStart(2, '0')}/${String(dueDateObj.month).padStart(2, '0')}/${dueDateObj.year}`;
}

function formatCreationDate(isoString) {
  if (!isoString) return '-';
  const date = new Date(isoString);
  return `${String(date.getDate()).padStart(2, '0')}/${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`;
}

function parseAssignmentTitle(rawTitle, isEsoBach = false) {
  if (!rawTitle) return { raList: [], criteriaList: [], criteriaText: '-', cleanTitle: '' };

  const prefix = isEsoBach ? 'CE' : 'RA';
  const codePattern = '(?:\\d+[a-zA-Z]+|\\d+\\.\\d+)';
  const listPattern = `((?:${codePattern}\\s*,\\s*)*${codePattern})`;

  const startRegex = new RegExp(`^${listPattern}\\s+(.+)$`);
  const startMatch = rawTitle.match(startRegex);

  if (startMatch) {
    const criteriaList = startMatch[1].split(',').map(c => c.trim());
    const criteriaText = criteriaList.join(', ');
    const cleanTitle = startMatch[2].trim();
    const raList = [...new Set(criteriaList.map(c => `${prefix}${c.match(/^(\d+)/)[1]}`))];
    return { raList, criteriaList, criteriaText, cleanTitle };
  }

  const endRegex = new RegExp(`^(.+?)\\s+${listPattern}$`);
  const endMatch = rawTitle.match(endRegex);

  if (endMatch) {
    const cleanTitle = endMatch[1].trim();
    const criteriaList = endMatch[2].split(',').map(c => c.trim());
    const criteriaText = criteriaList.join(', ');
    const raList = [...new Set(criteriaList.map(c => `${prefix}${c.match(/^(\d+)/)[1]}`))];
    return { raList, criteriaList, criteriaText, cleanTitle };
  }

  return { raList: [], criteriaList: [], criteriaText: '-', cleanTitle: rawTitle.trim() };
}

function getSavedNotebookCriteria(existingSheet, isEsoBach = false, courseName = '') {
  const props = PropertiesService.getDocumentProperties();
  const propKey = `NB_CRITERIA_${courseName}`;
  let rawCrit = '';

  if (existingSheet && existingSheet.getLastRow() >= 5 && existingSheet.getLastColumn() > 2) {
    const numCols = existingSheet.getLastColumn() - 2;
    const titles = existingSheet.getRange(3, 3, 1, numCols).getDisplayValues()[0];
    const criteriaRow = existingSheet.getRange(5, 3, 1, numCols).getDisplayValues()[0];

    const nbIdx = titles.findIndex(
      t => String(t || '').trim().toLowerCase() === NOTEBOOK_TASK_TITLE.toLowerCase()
    );

    if (nbIdx !== -1) {
      rawCrit = String(criteriaRow[nbIdx] || '').trim();
    }
  }

  if (!rawCrit || rawCrit === '-' || rawCrit === NOTEBOOK_ITEM_CRITERIA_LABEL) {
    const stored = props.getProperty(propKey);
    if (stored) {
      rawCrit = stored;
    }
  }

  if (!rawCrit || rawCrit === '-' || rawCrit === NOTEBOOK_ITEM_CRITERIA_LABEL) {
    return { criteriaList: [], criteriaText: '-', raList: [] };
  }

  const prefix = isEsoBach ? 'CE' : 'RA';
  const codeValidator = /^(?:\d+[a-zA-Z]+|\d+\.\d+)$/;
  const criteriaList = rawCrit
    .split(/[,;]+/)
    .map(c => c.trim())
    .filter(c => codeValidator.test(c));

  if (criteriaList.length === 0) {
    return { criteriaList: [], criteriaText: '-', raList: [] };
  }

  const cleanJoined = criteriaList.join(', ');
  if (courseName) {
    props.setProperty(propKey, cleanJoined);
  }

  const raList = [...new Set(criteriaList.map(c => `${prefix}${c.match(/^(\d+)/)[1]}`))];
  return {
    criteriaList,
    criteriaText: cleanJoined,
    raList
  };
}

function fetchCourseData(courseId, isEsoBach = false, notebookThreshold = NOTEBOOK_MAX_POINTS_THRESHOLD, existingRawSheet = null, courseName = '') {
  const rawStudents = fetchAllPages(
    params => Classroom.Courses.Students.list(courseId, params),
    'students'
  );

  const students = rawStudents
    .sort((a, b) => {
      const nameA = a.profile?.name?.familyName || a.profile?.name?.fullName || '';
      const nameB = b.profile?.name?.familyName || b.profile?.name?.fullName || '';
      return nameA.localeCompare(nameB);
    })
    .map(student => {
      const p = student.profile?.name || {};
      const displayName = (p.familyName && p.givenName) ? `${p.familyName}, ${p.givenName}` : (p.fullName || 'Unknown');
      return { id: student.userId, displayName };
    });

  const rawCourseWork = fetchAllPages(
    params => Classroom.Courses.CourseWork.list(courseId, params),
    'courseWork'
  ).reverse();

  const allSubmissions = fetchAllPages(
    params => Classroom.Courses.CourseWork.StudentSubmissions.list(courseId, '-', params),
    'studentSubmissions'
  );

  const gradesMap = {};
  const submissionLinksMap = {};

  allSubmissions.forEach(sub => {
    gradesMap[`${sub.courseWorkId}_${sub.userId}`] = sub.assignedGrade ?? sub.draftGrade ?? '-';
    if (sub.alternateLink) {
      submissionLinksMap[`${sub.courseWorkId}_${sub.userId}`] = sub.alternateLink;
    }
  });

  const regularAssignments = [];
  const notebookTasks = [];

  rawCourseWork.forEach(a => {
    const parsed = parseAssignmentTitle(a.title, isEsoBach);
    const hasCriteria = parsed.criteriaList.length > 0;
    const isLowPoints = typeof a.maxPoints === 'number' && a.maxPoints > 0 && a.maxPoints < notebookThreshold;

    if (!hasCriteria && isLowPoints) {
      notebookTasks.push({
        ...a,
        ...parsed,
        criteriaText: NOTEBOOK_ITEM_CRITERIA_LABEL,
        isNotebookItem: true
      });
    } else {
      regularAssignments.push({
        ...a,
        ...parsed,
        isNotebookItem: false
      });
    }
  });

  const orderedAssignments = [...regularAssignments];
  let totalNotebookMaxPoints = 0;

  const activeNotebookTasks = notebookTasks.filter(nt =>
    students.some(student => typeof gradesMap[`${nt.id}_${student.id}`] === 'number')
  );

  if (notebookTasks.length > 0) {
    orderedAssignments.push(...notebookTasks);

    if (activeNotebookTasks.length > 0) {
      totalNotebookMaxPoints = Number(
        activeNotebookTasks.reduce((sum, nt) => sum + nt.maxPoints, 0).toFixed(2)
      );

      const virtualId = 'VIRTUAL_CUADERNO_CLASE';
      const latestTask = activeNotebookTasks[activeNotebookTasks.length - 1];

      students.forEach(student => {
        let earnedSum = 0;
        let gradedMaxSum = 0;

        activeNotebookTasks.forEach(nt => {
          const g = gradesMap[`${nt.id}_${student.id}`];
          if (typeof g === 'number') {
            earnedSum += g;
            gradedMaxSum += nt.maxPoints;
          }
        });

        gradesMap[`${virtualId}_${student.id}`] = gradedMaxSum > 0
          ? Number(((earnedSum / gradedMaxSum) * totalNotebookMaxPoints).toFixed(2))
          : '-';
      });

      const resolvedCourseName = courseName || (existingRawSheet ? existingRawSheet.getName() : '');
      const savedNbCriteria = getSavedNotebookCriteria(existingRawSheet, isEsoBach, resolvedCourseName);

      orderedAssignments.push({
        id: virtualId,
        title: NOTEBOOK_TASK_TITLE,
        cleanTitle: NOTEBOOK_TASK_TITLE,
        maxPoints: totalNotebookMaxPoints,
        creationTime: activeNotebookTasks[0].creationTime,
        dueDate: latestTask.dueDate,
        criteriaList: savedNbCriteria.criteriaList,
        criteriaText: savedNbCriteria.criteriaText,
        raList: savedNbCriteria.raList,
        alternateLink: latestTask.alternateLink || '',
        isNotebookItem: false,
        isNotebookSummary: true
      });
    }
  }

  const assignments = orderedAssignments.map((a, index) => ({
    ...a,
    rawColIndex: index + 3
  }));

  return {
    students,
    assignments,
    gradesMap,
    submissionLinksMap,
    notebookTasksCount: activeNotebookTasks.length,
    notebookTotalMaxPoints: totalNotebookMaxPoints
  };
}

function extractCurriculumStructure(assignments, isEsoBach = false) {
  const prefix = isEsoBach ? 'CE' : 'RA';
  const allCriteria = [...new Set(assignments.flatMap(a => a.criteriaList))].sort((a, b) => {
    const numA = parseInt(a.match(/^\d+/)[0], 10);
    const numB = parseInt(b.match(/^\d+/)[0], 10);
    if (numA !== numB) return numA - numB;
    return a.localeCompare(b, undefined, { numeric: true });
  });

  const groupMap = {};
  allCriteria.forEach(crit => {
    const groupNum = crit.match(/^(\d+)/)[1];
    const groupKey = `${prefix}${groupNum}`;
    if (!groupMap[groupKey]) groupMap[groupKey] = [];
    groupMap[groupKey].push(crit);
  });

  return Object.keys(groupMap)
    .sort((a, b) => Number(a.replace(prefix, '')) - Number(b.replace(prefix, '')))
    .map(ra => ({ ra, criteria: groupMap[ra] }));
}

function syncConfigSheet(structure, configSheetName, isEsoBach = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(configSheetName);

  const existingCritWeights = {};
  const existingCritNames   = {};
  const existingRaWeights   = {};
  const existingRaNames     = {};

  if (sheet && sheet.getLastRow() > 1) {
    const data = sheet.getDataRange().getValues();
    const displayData = sheet.getDataRange().getDisplayValues();
    for (let i = 1; i < data.length; i++) {
      const critCode = String(displayData[i][1] || '').trim();
      const critDesc = String(data[i][2] || '').trim();
      const critW    = data[i][3];

      const raCode   = String(displayData[i][5] || '').trim();
      const raDesc   = String(data[i][6] || '').trim();
      const raW      = data[i][7];

      if (critCode) {
        if (critDesc) existingCritNames[critCode] = critDesc;
        if (typeof critW === 'number') existingCritWeights[critCode] = critW;
      }
      if (raCode && !raCode.startsWith('TOTAL')) {
        if (raDesc) existingRaNames[raCode] = raDesc;
        if (typeof raW === 'number') existingRaWeights[raCode] = raW;
      }
    }
    sheet.clear();
  } else if (!sheet) {
    sheet = ss.insertSheet(configSheetName);
  }

  const allCriteriaList = structure.flatMap(s => s.criteria);
  const totalCritRows = allCriteriaList.length;
  const totalRaRows = structure.length;
  const groupLabel = isEsoBach ? 'CE' : 'RA';

  const dataRowCount = Math.max(totalCritRows, totalRaRows + 1, 2);
  const raEndRow = Math.max(totalRaRows + 1, 2);

  const rows = [[
    groupLabel,
    'Criterio',
    'Descripción del Criterio',
    isEsoBach ? 'Peso Global Curso (%)' : 'Peso en RA (%)',
    '',
    groupLabel,
    isEsoBach ? 'Descripción Competencia Específica' : 'Descripción del RA',
    isEsoBach ? 'Peso Implícito CE (%)' : 'Peso en Módulo (%)',
    '',
    isEsoBach ? 'Control Global Criterios' : 'RA (Control Criterios)',
    'Suma Criterios (%)',
    'Estado Criterios',
    '',
    'Suma Total Curso (%)',
    'Estado Curso'
  ]];

  const defaultRaWeight = totalRaRows > 0 ? Number((1 / totalRaRows).toFixed(4)) : 0;
  const equalGlobalCritWeight = totalCritRows > 0 ? Number((1 / totalCritRows).toFixed(6)) : 0;

  const flatCriteria = [];
  structure.forEach(item => {
    const defaultCritWeight = isEsoBach
      ? equalGlobalCritWeight
      : Number((1 / item.criteria.length).toFixed(4));

    item.criteria.forEach(crit => {
      flatCriteria.push({
        ra: item.ra,
        crit,
        desc: existingCritNames[crit] || '',
        weight: isEsoBach
          ? equalGlobalCritWeight
          : (existingCritWeights[crit] !== undefined ? existingCritWeights[crit] : defaultCritWeight)
      });
    });
  });

  for (let i = 0; i < dataRowCount; i++) {
    const sheetRow = i + 2;
    const row = ['', '', '', '', '', '', '', '', '', '', '', '', '', '', ''];

    if (i < totalCritRows) {
      row[0] = flatCriteria[i].ra;
      row[1] = flatCriteria[i].crit;
      row[2] = flatCriteria[i].desc;
      row[3] = flatCriteria[i].weight;
    }

    if (i < totalRaRows) {
      const raName = structure[i].ra;
      row[5] = raName;
      row[6] = existingRaNames[raName] || '';
      if (isEsoBach) {
        row[7] = `=SUMIF($A$2:$A$50; F${sheetRow}; $D$2:$D$50)`;
      } else {
        row[7] = existingRaWeights[raName] !== undefined ? existingRaWeights[raName] : defaultRaWeight;
      }
    } else if (i === totalRaRows && totalRaRows > 0) {
      row[5] = 'TOTAL CURSO';
      row[6] = '';
      row[7] = `=SUM(H2:H${raEndRow})`;
    }

    if (isEsoBach) {
      if (i === 0 && totalCritRows > 0) {
        row[9]  = 'TODOS LOS CRITERIOS';
        row[10] = `=SUM(D2:D${totalCritRows + 1})`;
        row[11] = `=IF(ROUND(K2; 4)=1; "OK (100% Equiponderado)"; "Revisar (" & TEXT(K2; "0%") & ")")`;
      }
    } else {
      if (i === 0 && totalCritRows > 0) {
        row[9] = `=SORT(UNIQUE(FILTER(A2:A50; A2:A50<>"")))`;
      }
      if (i < totalRaRows) {
        row[10] = `=IF(J${sheetRow}=""; ""; SUMIF($A$2:$A$50; J${sheetRow}; $D$2:$D$50))`;
        row[11] = `=IF(J${sheetRow}=""; ""; IF(ROUND(K${sheetRow}; 4)=1; "OK (100%)"; "Revisar (" & TEXT(K${sheetRow}; "0%") & ")"))`;
      }
    }

    if (i === 0 && totalRaRows > 0) {
      row[13] = `=SUM(H2:H${raEndRow})`;
      row[14] = `=IF(ROUND(N2; 4)=1; "OK (100%)"; "Revisar (" & TEXT(N2; "0%") & ")")`;
    }

    rows.push(row);
  }

  // Protect criterion codes (Column B) from being auto-parsed as dates (e.g. 1.2 -> 1/2/2026)
  sheet.getRange(2, 1, rows.length, 2).setNumberFormat('@STRING@');
  sheet.getRange(1, 1, rows.length, 15).setValues(rows);

  sheet.getRange('A1:D1').setFontWeight('bold').setBackground('#e8f0fe').setFontColor('#1a73e8');
  sheet.getRange('F1:H1').setFontWeight('bold').setBackground('#e6f4ea').setFontColor('#137333');
  sheet.getRange('J1:L1').setFontWeight('bold').setBackground('#fef7e0').setFontColor('#b06000');
  sheet.getRange('N1:O1').setFontWeight('bold').setBackground('#f3e8fd').setFontColor('#7627bb');

  if (totalCritRows > 0) {
    sheet.getRange(2, 4, totalCritRows, 1).setNumberFormat('0%');
    sheet.getRange(2, 3, totalCritRows, 1).setWrap(true);
  }

  const cfRules = [];

  if (totalRaRows > 0) {
    const totalRowIdx = totalRaRows + 2;
    sheet.getRange(2, 7, totalRaRows, 1).setWrap(true);
    sheet.getRange(2, 8, totalRaRows + 1, 1).setNumberFormat('0%');
    sheet.getRange(totalRowIdx, 6, 1, 3).setFontWeight('bold').setBackground('#f1f3f4');

    const auditRows = isEsoBach ? 1 : totalRaRows;
    sheet.getRange(2, 10, auditRows, 1).setHorizontalAlignment('center').setFontWeight('bold');
    sheet.getRange(2, 11, auditRows, 1).setNumberFormat('0%').setHorizontalAlignment('center');
    const critStatusRange = sheet.getRange(2, 12, auditRows, 1);
    critStatusRange.setHorizontalAlignment('center').setFontWeight('bold');

    sheet.getRange('N2').setNumberFormat('0%').setHorizontalAlignment('center').setFontWeight('bold');
    const modStatusRange = sheet.getRange('O2');
    modStatusRange.setHorizontalAlignment('center').setFontWeight('bold');

    [critStatusRange, modStatusRange].forEach(rng => {
      cfRules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextStartsWith('OK')
          .setBackground('#e6f4ea')
          .setFontColor('#137333')
          .setRanges([rng])
          .build(),
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextStartsWith('Revisar')
          .setBackground('#fce8e6')
          .setFontColor('#c5221f')
          .setRanges([rng])
          .build()
      );
    });
  }

  if (cfRules.length > 0) {
    sheet.setConditionalFormatRules(cfRules);
  }

  sheet.autoResizeColumns(1, 15);
  sheet.setColumnWidth(3, 460);
  sheet.setColumnWidth(7, 460);
  sheet.setColumnWidth(5, 25);
  sheet.setColumnWidth(9, 25);
  sheet.setColumnWidth(13, 25);

  sheet.getRange(1, 1, rows.length, 15).setVerticalAlignment('middle');
  sheet.autoResizeRows(1, rows.length);
}

function applyGradeColorRules(sheet, range) {
  const redRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(4.5)
    .setBackground('#fce8e6')
    .setFontColor('#c5221f')
    .setRanges([range])
    .build();

  const amberRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(4.5, 4.9999)
    .setBackground('#fef7e0')
    .setFontColor('#b06000')
    .setRanges([range])
    .build();

  const greenRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(5)
    .setBackground('#e6f4ea')
    .setFontColor('#137333')
    .setRanges([range])
    .build();

  sheet.setConditionalFormatRules([redRule, amberRule, greenRule]);
}

function buildAssignmentsMatrix({ students, assignments, gradesMap, submissionLinksMap = {} }, existingSheet) {
  const savedRecoverableByTitle = {};
  if (existingSheet && existingSheet.getLastRow() >= 6 && existingSheet.getLastColumn() > 2) {
    const prevTitles = existingSheet.getRange(3, 3, 1, existingSheet.getLastColumn() - 2).getDisplayValues()[0];
    const prevFlags  = existingSheet.getRange(6, 3, 1, existingSheet.getLastColumn() - 2).getValues()[0];
    prevTitles.forEach((title, idx) => {
      if (title) {
        savedRecoverableByTitle[String(title).trim()] = prevFlags[idx] !== false;
      }
    });
  }

  assignments.forEach(a => {
    if (a.isNotebookSummary || a.isNotebookItem || a.cleanTitle === NOTEBOOK_TASK_TITLE) {
      a.isRecoverable = false;
    } else {
      a.isRecoverable = savedRecoverableByTitle[a.cleanTitle] !== undefined
        ? savedRecoverableByTitle[a.cleanTitle]
        : true;
    }
  });

  const creationDateRow = ['', 'Created Date', ...assignments.map(a => formatCreationDate(a.creationTime))];
  const dueDateRow      = ['', 'Due Date', ...assignments.map(a => formatDueDate(a.dueDate))];
  const headerRow       = [
    'Student ID',
    'Full Name',
    ...assignments.map(a => a.alternateLink
      ? `=HYPERLINK("${a.alternateLink}"; "${a.cleanTitle.replace(/"/g, '""')}")`
      : a.cleanTitle
    )
  ];
  const maxPointsRow    = ['', 'Max Points', ...assignments.map(a => a.maxPoints ?? 'Ungraded')];
  const criteriaRow     = ['', 'Criteria', ...assignments.map(a => a.criteriaText)];
  const recoverableRow  = ['', 'Recuperable', ...assignments.map(a => a.isRecoverable)];
  
  const matrix = [creationDateRow, dueDateRow, headerRow, maxPointsRow, criteriaRow, recoverableRow];

  students.forEach(student => {
    const studentGrades = assignments.map(a => {
      const val = gradesMap[`${a.id}_${student.id}`] ?? '-';
      const subLink = submissionLinksMap[`${a.id}_${student.id}`];

      if (typeof val === 'number' && subLink) {
        return `=HYPERLINK("${subLink}"; ${toSpanishFormulaNumber(val)})`;
      }
      return val;
    });
    matrix.push([student.id, student.displayName, ...studentGrades]);
  });

  return matrix;
}

function writeAssignmentsSheet(matrix, sheetName, assignments = [], courseLink = '') {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  sheet.clear();

  const numRows = matrix.length;
  const numCols = matrix[0].length;

  if (numCols > 2) {
    // Prevent single criteria like "1.2" or "5.1" in Row 5 from becoming dates
    sheet.getRange(5, 3, 1, numCols - 2).setNumberFormat('@STRING@');
  }

  sheet.getRange(1, 1, numRows, numCols).setValues(matrix);
  sheet.getRange(1, 1, 2, numCols).setFontSize(9).setFontColor('#5f6368').setBackground('#f8f9fa');
  sheet.getRange(3, 1, 1, numCols).setFontWeight('bold').setBackground('#e8eaed').setWrap(true);
  sheet.getRange(4, 1, 1, numCols).setFontStyle('italic').setBackground('#f1f3f4');
  sheet.getRange(5, 1, 1, numCols).setFontWeight('bold').setFontColor('#1a73e8').setBackground('#e8f0fe').setWrap(true);
  sheet.getRange(6, 1, 1, numCols).setFontWeight('bold').setFontColor('#137333').setBackground('#e6f4ea');

  if (courseLink) {
    sheet.getRange('B1')
      .setFormula(`=HYPERLINK("${courseLink}"; "Abrir Classroom ↗")`)
      .setFontWeight('bold')
      .setFontColor('#1a73e8');
  }

  sheet.autoResizeColumn(2);
  sheet.hideColumns(1);

  if (numCols > 2) {
    const assignmentColsCount = numCols - 2;
    sheet.setColumnWidths(3, assignmentColsCount, 95);
    sheet.getRange(1, 3, 2, assignmentColsCount).setHorizontalAlignment('center');
    sheet.getRange(4, 3, 3, assignmentColsCount).setHorizontalAlignment('center');
    sheet.getRange(4, 3, 1, assignmentColsCount).setNumberFormat('0.##');
    sheet.getRange(6, 3, 1, assignmentColsCount).insertCheckboxes();

    assignments.forEach((a, idx) => {
      const colNum = idx + 3;
      if (a.isNotebookItem) {
        sheet.getRange(3, colNum, 1, 1).setBackground('#f8f1ff').setFontColor('#7627bb');
        sheet.getRange(5, colNum, 1, 1).setBackground('#f8f1ff').setFontColor('#7627bb').setFontStyle('italic');
        sheet.getRange(6, colNum, 1, 1).setBackground('#f1f3f4').setFontColor('#5f6368');
      } else if (a.isNotebookSummary) {
        sheet.getRange(3, colNum, 1, 1).setBackground('#e8d5fc').setFontColor('#5c1699');
        sheet.getRange(4, colNum, 1, 1).setFontWeight('bold').setFontColor('#5c1699');

        const nbCritCell = sheet.getRange(5, colNum, 1, 1);
        nbCritCell
          .setNumberFormat('@STRING@')
          .setBackground('#fff8e1')
          .setFontColor('#b06000')
          .setBorder(true, true, true, true, false, false, '#f9ab00', SpreadsheetApp.BorderStyle.SOLID)
          .setNote('Celda editable: escribe aquí los criterios separados por coma (ej: 1a, 2b o 1.1, 2.3) a los que aplica Cuaderno de clase. Se recalculará automáticamente.');

        sheet.getRange(6, colNum, 1, 1).setBackground('#f1f3f4').setFontColor('#5f6368');
        if (numRows > 6) {
          sheet.getRange(7, colNum, numRows - 6, 1).setFontWeight('bold').setBackground('#faf5ff');
        }
      }
    });

    if (numRows > 6) {
      const gradesRange = sheet.getRange(7, 3, numRows - 6, assignmentColsCount);
      gradesRange.setHorizontalAlignment('center').setNumberFormat('0.##');

      const overMaxRule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND(ISNUMBER(C7); ISNUMBER(C$4); C7>C$4)')
        .setBackground('#fce8e6')
        .setFontColor('#c5221f')
        .setBold(true)
        .setRanges([gradesRange])
        .build();

      sheet.setConditionalFormatRules([overMaxRule]);
    }
  }

  sheet.setFrozenRows(6);
  sheet.setFrozenColumns(2);
}

function colToLetter(col) {
  let letter = '';
  while (col > 0) {
    let temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

function buildCriteriaBreakdownSheet(students, assignments, structure, rawSheetName, configSheetName, criteriaSheetName, submissionLinksMap = {}, isFilteredPeriod = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(criteriaSheetName) || ss.insertSheet(criteriaSheetName);
  sheet.clear();

  const allCriteria = structure.flatMap(s => s.criteria);
  const critAvgColMap = {};

  if (allCriteria.length === 0) {
    sheet.getRange('A1').setValue('No hay criterios evaluados en el periodo seleccionado.');
    return critAvgColMap;
  }

  const row1 = ['Student ID', 'Full Name'];
  const row2 = ['', 'Descripción'];
  const row3 = ['', 'Tarea / Media'];
  const row4 = ['', 'Escala / Entrega'];

  const blocks = [];
  let currentCol = 3;

  allCriteria.forEach(crit => {
    const matchingAssignments = assignments.filter(a => a.criteriaList.includes(crit));
    const startCol = currentCol;

    matchingAssignments.forEach((a, idx) => {
      row1.push(idx === 0 ? crit : '');
      row2.push(idx === 0 ? `=IFERROR(INDEX('${configSheetName}'!$C:$C; MATCH("${crit}"; '${configSheetName}'!$B:$B; 0)); "")` : '');
      row3.push(
        a.alternateLink
          ? `=HYPERLINK("${a.alternateLink}"; "${a.cleanTitle.replace(/"/g, '""')}")`
          : a.cleanTitle
      );
      row4.push(a.dueDateRaw || formatDueDate(a.dueDate));
      currentCol++;
    });

    const endTaskCol = currentCol - 1;
    const avgCol = currentCol;
    const avgColLetter = colToLetter(avgCol);

    row1.push(matchingAssignments.length === 0 ? crit : '');
    row2.push(matchingAssignments.length === 0 ? `=IFERROR(INDEX('${configSheetName}'!$C:$C; MATCH("${crit}"; '${configSheetName}'!$B:$B; 0)); "")` : '');
    row3.push(`MEDIA ${crit}`);
    row4.push('Nota 0-10');

    critAvgColMap[crit] = avgColLetter;
    blocks.push({ crit, startCol, endTaskCol, avgCol, matchingAssignments });
    currentCol++;
  });

  const grid = [row1, row2, row3, row4];

  students.forEach((student, sIdx) => {
    const evalRowNum = sIdx + 5;
    const rawRowNum  = sIdx + 7;
    const studentRow = [student.id, student.displayName];

    blocks.forEach(block => {
      block.matchingAssignments.forEach(a => {
        const rawColLet = colToLetter(a.rawColIndex);
        const rawCell = `'${rawSheetName}'!${rawColLet}${rawRowNum}`;
        const maxPointsExpr = (a.isNotebookSummary && isFilteredPeriod && typeof a.maxPoints === 'number')
          ? toSpanishFormulaNumber(a.maxPoints)
          : `'${rawSheetName}'!${rawColLet}$4`;

        const scoreExpr = `(${rawCell}/${maxPointsExpr})*10`;
        const subLink = submissionLinksMap[`${a.id}_${student.id}`];

        const linkedOrPlainExpr = subLink
          ? `HYPERLINK("${subLink}"; ${scoreExpr})`
          : scoreExpr;

        studentRow.push(`=IF(AND(ISNUMBER(${rawCell}); ISNUMBER(${maxPointsExpr}); ${maxPointsExpr}>0); ${linkedOrPlainExpr}; "-")`);
      });

      if (block.matchingAssignments.length > 0) {
        const startLet = colToLetter(block.startCol);
        const endLet = colToLetter(block.endTaskCol);
        studentRow.push(`=IFERROR(AVERAGE(${startLet}${evalRowNum}:${endLet}${evalRowNum}); "-")`);
      } else {
        studentRow.push('-');
      }
    });

    grid.push(studentRow);
  });

  const totalRows = grid.length;
  const totalCols = grid[0].length;
  sheet.getRange(1, 3, 1, totalCols - 2).setNumberFormat('@STRING@');
  sheet.getRange(1, 1, totalRows, totalCols).setValues(grid);

  sheet.getRange(1, 1, 4, totalCols).setHorizontalAlignment('center');
  sheet.getRange(1, 1, 1, totalCols).setFontWeight('bold').setBackground('#e8f0fe').setFontColor('#1a73e8');
  sheet.getRange(2, 1, 1, totalCols).setFontSize(8).setFontStyle('italic').setFontColor('#3c4043').setBackground('#f4f8fe').setWrap(true);
  sheet.getRange(3, 1, 1, totalCols).setFontWeight('bold').setBackground('#f8f9fa').setWrap(true);
  sheet.getRange(4, 1, 1, totalCols).setFontSize(9).setFontColor('#5f6368').setBackground('#f1f3f4');

  if (totalRows > 4) {
    const gradesRange = sheet.getRange(5, 3, totalRows - 4, totalCols - 2);
    gradesRange.setNumberFormat('0.00').setHorizontalAlignment('center');
    applyGradeColorRules(sheet, gradesRange);
  }

  blocks.forEach(block => {
    sheet.getRange(3, block.avgCol, totalRows - 2, 1).setFontWeight('bold');
    sheet.getRange(3, block.avgCol, 2, 1)
      .setBackground('#e8f0fe')
      .setFontColor('#174ea6');
  });

  sheet.autoResizeColumn(2);
  sheet.hideColumns(1);
  sheet.setColumnWidths(3, totalCols - 2, 90);
  sheet.setFrozenRows(4);
  sheet.setFrozenColumns(2);

  return critAvgColMap;
}

function buildEvaluationSheet(students, structure, criteriaSheetName, critAvgColMap, configSheetName, evalSheetName, isEsoBach = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(evalSheetName) || ss.insertSheet(evalSheetName);
  sheet.clear();

  const allCriteria = structure.flatMap(s => s.criteria);
  const allRAs = structure.map(s => s.ra);

  if (allCriteria.length === 0) {
    sheet.getRange('A1').setValue('No hay criterios evaluados en el periodo seleccionado.');
    return;
  }

  const row1 = ['Student ID', 'Full Name'];
  const row2 = ['', ''];
  const row3 = ['', 'Descripción'];
  const row4 = ['', 'Ponderación'];

  const evalCritColMap = {};
  let currentCol = 3;
  const firstCritCol = 3;

  allCriteria.forEach((crit, idx) => {
    const colLet = colToLetter(currentCol);
    row1.push(idx === 0 ? 'CRITERIOS DE EVALUACIÓN (Media 0-10)' : '');
    row2.push(crit);
    row3.push(`=IFERROR(INDEX('${configSheetName}'!$C:$C; MATCH(${colLet}2; '${configSheetName}'!$B:$B; 0)); "")`);
    row4.push(`=IFERROR(INDEX('${configSheetName}'!$D:$D; MATCH(${colLet}2; '${configSheetName}'!$B:$B; 0)); 0)`);
    evalCritColMap[crit] = currentCol;
    currentCol++;
  });
  const lastCritCol = currentCol - 1;

  const firstRaCol = currentCol;
  allRAs.forEach((ra, idx) => {
    const colLet = colToLetter(currentCol);
    row1.push(idx === 0 ? (isEsoBach ? 'COMPETENCIAS ESPECÍFICAS (Informativo)' : 'RESULTADOS DE APRENDIZAJE (Ponderados)') : '');
    row2.push(ra);
    row3.push(`=IFERROR(INDEX('${configSheetName}'!$G:$G; MATCH(${colLet}2; '${configSheetName}'!$F:$F; 0)); "")`);
    row4.push(`=IFERROR(INDEX('${configSheetName}'!$H:$H; MATCH(${colLet}2; '${configSheetName}'!$F:$F; 0)); 0)`);
    currentCol++;
  });
  const lastRaCol = currentCol - 1;

  const finalCol = currentCol;
  row1.push('FINAL');
  row2.push('Nota Final');
  row3.push(isEsoBach ? 'Media Equiponderada Criterios' : 'Calificación del Módulo');
  row4.push(
    isEsoBach
      ? `=SUM(${colToLetter(firstCritCol)}4:${colToLetter(lastCritCol)}4)`
      : `=SUM(${colToLetter(firstRaCol)}4:${colToLetter(lastRaCol)}4)`
  );

  const grid = [row1, row2, row3, row4];

  students.forEach((student, sIdx) => {
    const rowNum = sIdx + 5;
    const studentRow = [student.id, student.displayName];

    allCriteria.forEach(crit => {
      const sourceColLet = critAvgColMap[crit];
      studentRow.push(`='${criteriaSheetName}'!${sourceColLet}${rowNum}`);
    });

    structure.forEach(item => {
      const startCritLet = colToLetter(evalCritColMap[item.criteria[0]]);
      const endCritLet = colToLetter(evalCritColMap[item.criteria[item.criteria.length - 1]]);
      const gradesRange = `${startCritLet}${rowNum}:${endCritLet}${rowNum}`;
      const weightsRange = `${startCritLet}$4:${endCritLet}$4`;

      const formula = isEsoBach
        ? `=IFERROR(AVERAGE(${gradesRange}); "-")`
        : `=IFERROR(SUMPRODUCT(FILTER(${gradesRange}; ISNUMBER(${gradesRange})); FILTER(${weightsRange}; ISNUMBER(${gradesRange}))) / SUM(FILTER(${weightsRange}; ISNUMBER(${gradesRange}))); "-")`;
      studentRow.push(formula);
    });

    if (isEsoBach) {
      const allCritGradesRange = `${colToLetter(firstCritCol)}${rowNum}:${colToLetter(lastCritCol)}${rowNum}`;
      studentRow.push(`=IFERROR(AVERAGE(${allCritGradesRange}); "-")`);
    } else {
      const raGradesRange = `${colToLetter(firstRaCol)}${rowNum}:${colToLetter(lastRaCol)}${rowNum}`;
      const raWeightsRange = `${colToLetter(firstRaCol)}$4:${colToLetter(lastRaCol)}$4`;
      studentRow.push(`=IFERROR(SUMPRODUCT(FILTER(${raGradesRange}; ISNUMBER(${raGradesRange})); FILTER(${raWeightsRange}; ISNUMBER(${raGradesRange}))) / SUM(FILTER(${raWeightsRange}; ISNUMBER(${raGradesRange}))); "-")`);
    }

    grid.push(studentRow);
  });

  const totalRows = grid.length;
  const totalCols = grid[0].length;
  sheet.getRange(2, 3, 1, totalCols - 2).setNumberFormat('@STRING@');
  sheet.getRange(1, 1, totalRows, totalCols).setValues(grid);

  sheet.getRange(1, 1, 2, totalCols).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(1, 3, 2, allCriteria.length).setBackground('#e8f0fe').setFontColor('#1a73e8');
  sheet.getRange(1, firstRaCol, 2, allRAs.length).setBackground('#e6f4ea').setFontColor('#137333');
  sheet.getRange(1, finalCol, 2, 1).setBackground('#fce8e6').setFontColor('#c5221f');

  sheet.getRange(2, finalCol).setNote(
    'Regla de cálculo:\n' +
    '• Los ceros (0) SÍ computan como 0,00.\n' +
    '• Los guiones ("-") NO computan (tareas exentas o pendientes).\n' +
    '• Los criterios/RA aún sin evaluar redistribuyen su peso proporcionalmente.'
  );

  sheet.getRange(3, 1, 1, totalCols)
    .setFontSize(8)
    .setFontStyle('italic')
    .setFontColor('#3c4043')
    .setBackground('#f8f9fa')
    .setHorizontalAlignment('center')
    .setWrap(true);

  sheet.getRange(4, 1, 1, totalCols).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(4, 3, 1, totalCols - 2).setNumberFormat('0%').setBackground('#f1f3f4').setFontSize(9);

  if (totalRows > 4) {
    const gradesRange = sheet.getRange(5, 3, totalRows - 4, totalCols - 2);
    gradesRange.setNumberFormat('0.00').setHorizontalAlignment('center');
    sheet.getRange(5, finalCol, totalRows - 4, 1).setFontWeight('bold');
    applyGradeColorRules(sheet, gradesRange);
  }

  sheet.autoResizeColumn(2);
  sheet.hideColumns(1);
  sheet.setColumnWidths(3, totalCols - 2, 95);
  sheet.setFrozenRows(4);
  sheet.setFrozenColumns(2);
}

function buildActaSheet(students, structure, evalSheetName, configSheetName, actaSheetName, courseName, isEsoBach = false, period = PERIOD_GLOBAL) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(actaSheetName) || ss.insertSheet(actaSheetName);
  sheet.clear();

  const allCriteria = structure.flatMap(s => s.criteria);
  const allRAs = structure.map(s => s.ra);

  if (allRAs.length === 0 || students.length === 0) {
    sheet.getRange('A1').setValue(`No hay datos evaluados para el periodo [${period}].`);
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  const firstRaEvalCol = 3 + allCriteria.length;
  const finalEvalColLet = colToLetter(firstRaEvalCol + allRAs.length);

  const tableHeaderRow = 6;
  const firstStudentRow = 7;
  const lastStudentRow = firstStudentRow + students.length - 1;

  const raColsCount = allRAs.length;
  const finalExactColIdx = 3 + raColsCount;
  const finalBoletinColIdx = finalExactColIdx + 1;
  const statusColIdx = finalExactColIdx + 2;
  const obsColIdx = finalExactColIdx + 3;

  const finalExactLet = colToLetter(finalExactColIdx);
  const finalBoletinLet = colToLetter(finalBoletinColIdx);
  const statusLet = colToLetter(statusColIdx);

  sheet.getRange('A1').setValue(`ACTA DE EVALUACIÓN — ${courseName.toUpperCase()} [${period.toUpperCase()}]`)
    .setFontWeight('bold').setFontSize(13).setFontColor('#1a73e8');
  sheet.getRange('A2').setValue(`Sistema: ${isEsoBach ? MODE_ESO_BACH : MODE_FP}  |  Periodo: ${period}  |  Generado: ${todayStr}`)
    .setFontSize(9).setFontColor('#5f6368');

  const kpiHeaders = [
    'Nº Alumnos Evaluados',
    'Aprobados (≥ 5)',
    '% Aprobados',
    'Suspensos (< 5)',
    '% Suspensos',
    'Nota Media Grupo'
  ];
  const kpiFormulas = [[
    `=COUNT(${finalExactLet}${firstStudentRow}:${finalExactLet}${lastStudentRow})`,
    `=COUNTIF(${finalExactLet}${firstStudentRow}:${finalExactLet}${lastStudentRow}; ">=5")`,
    `=IFERROR(C5/B5; 0)`,
    `=COUNTIF(${finalExactLet}${firstStudentRow}:${finalExactLet}${lastStudentRow}; "<5")`,
    `=IFERROR(E5/B5; 0)`,
    `=IFERROR(AVERAGE(${finalExactLet}${firstStudentRow}:${finalExactLet}${lastStudentRow}); "-")`
  ]];

  sheet.getRange(4, 2, 1, 6).setValues([kpiHeaders])
    .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center')
    .setBackground('#e8eaed').setFontColor('#202124');

  sheet.getRange(5, 2, 1, 6).setFormulas(kpiFormulas)
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center')
    .setBackground('#f8f9fa');

  sheet.getRange('D5').setNumberFormat('0.0%').setFontColor('#137333').setBackground('#e6f4ea');
  sheet.getRange('F5').setNumberFormat('0.0%').setFontColor('#c5221f').setBackground('#fce8e6');
  sheet.getRange('G5').setNumberFormat('0.00').setFontColor('#1a73e8');

  const headers = [
    'Nº',
    'Apellidos y Nombre',
    ...allRAs,
    'Nota Exacta',
    'Nota Boletín',
    'Calificación Acta',
    isEsoBach ? 'CE Pendientes (< 5)' : 'RA Suspensos (< 5)'
  ];

  const rows = [headers];

  students.forEach((student, idx) => {
    const evalRow = idx + 5;
    const actaRow = firstStudentRow + idx;

    const raLinks = allRAs.map((ra, rIdx) => {
      const evalColLet = colToLetter(firstRaEvalCol + rIdx);
      return `='${evalSheetName}'!${evalColLet}${evalRow}`;
    });

    const firstRaLet = colToLetter(3);
    const lastRaLet = colToLetter(2 + raColsCount);
    const raRangeStr = `${firstRaLet}${actaRow}:${lastRaLet}${actaRow}`;
    const raHeaderStr = `$${firstRaLet}$${tableHeaderRow}:$${lastRaLet}$${tableHeaderRow}`;

    const exactFormula = `='${evalSheetName}'!${finalEvalColLet}${evalRow}`;
    const boletinFormula = `=IF(ISNUMBER(${finalExactLet}${actaRow}); ROUND(${finalExactLet}${actaRow}; 0); "-")`;
    const statusFormula = `=IF(NOT(ISNUMBER(${finalExactLet}${actaRow})); "SIN EVALUAR"; IF(${finalExactLet}${actaRow}>=5; "APROBADO"; "SUSPENSO"))`;
    const failedListFormula = `=IFERROR(TEXTJOIN(", "; TRUE; FILTER(${raHeaderStr}; ISNUMBER(${raRangeStr}); ${raRangeStr}<5)); "Ninguno")`;

    rows.push([
      idx + 1,
      student.displayName,
      ...raLinks,
      exactFormula,
      boletinFormula,
      statusFormula,
      failedListFormula
    ]);
  });

  const summaryRowIdx = lastStudentRow + 1;
  const summaryRow = ['', 'MEDIA / % SUSPENSOS POR BLOQUE'];
  for (let c = 0; c < raColsCount; c++) {
    const colLet = colToLetter(3 + c);
    summaryRow.push(`=IFERROR(AVERAGE(${colLet}${firstStudentRow}:${colLet}${lastStudentRow}); "-")`);
  }
  summaryRow.push(
    `=IFERROR(AVERAGE(${finalExactLet}${firstStudentRow}:${finalExactLet}${lastStudentRow}); "-")`,
    `=IFERROR(AVERAGE(${finalBoletinLet}${firstStudentRow}:${finalBoletinLet}${lastStudentRow}); "-")`,
    `=COUNTIF(${statusLet}${firstStudentRow}:${statusLet}${lastStudentRow}; "APROBADO") & " Aprob. / " & COUNTIF(${statusLet}${firstStudentRow}:${statusLet}${lastStudentRow}; "SUSPENSO") & " Susp."`,
    ''
  );
  rows.push(summaryRow);

  const totalCols = headers.length;
  sheet.getRange(tableHeaderRow, 1, rows.length, totalCols).setValues(rows);

  sheet.getRange(tableHeaderRow, 1, 1, totalCols)
    .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true)
    .setBackground('#1a73e8').setFontColor('#ffffff');

  sheet.getRange(firstStudentRow, 1, students.length, 1).setHorizontalAlignment('center').setFontColor('#5f6368');
  sheet.getRange(firstStudentRow, 2, students.length, 1).setFontWeight('bold');

  const numericGradesRange = sheet.getRange(firstStudentRow, 3, students.length, raColsCount + 1);
  numericGradesRange.setNumberFormat('0.00').setHorizontalAlignment('center');

  const boletinRange = sheet.getRange(firstStudentRow, finalBoletinColIdx, students.length, 1);
  boletinRange.setNumberFormat('0').setHorizontalAlignment('center').setFontWeight('bold');

  const statusRange = sheet.getRange(firstStudentRow, statusColIdx, students.length, 1);
  statusRange.setHorizontalAlignment('center').setFontWeight('bold');

  sheet.getRange(firstStudentRow, obsColIdx, students.length, 1).setHorizontalAlignment('center').setFontSize(9);

  sheet.getRange(summaryRowIdx, 1, 1, totalCols)
    .setFontWeight('bold').setBackground('#f1f3f4').setHorizontalAlignment('center');
  sheet.getRange(summaryRowIdx, 2).setHorizontalAlignment('left');
  sheet.getRange(summaryRowIdx, 3, 1, raColsCount + 2).setNumberFormat('0.00');

  const cfRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(4.5)
      .setBackground('#fce8e6').setFontColor('#c5221f')
      .setRanges([numericGradesRange, boletinRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(4.5, 4.9999)
      .setBackground('#fef7e0').setFontColor('#b06000')
      .setRanges([numericGradesRange, boletinRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(5)
      .setBackground('#e6f4ea').setFontColor('#137333')
      .setRanges([numericGradesRange, boletinRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('APROBADO')
      .setBackground('#e6f4ea').setFontColor('#137333')
      .setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('SUSPENSO')
      .setBackground('#fce8e6').setFontColor('#c5221f')
      .setRanges([statusRange]).build()
  ];
  sheet.setConditionalFormatRules(cfRules);

  sheet.getRange(tableHeaderRow, 1, rows.length, totalCols)
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  sheet.autoResizeColumns(1, totalCols);
  sheet.setColumnWidth(1, 42);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(statusColIdx, 125);
  sheet.setColumnWidth(obsColIdx, 175);

  sheet.setFrozenRows(tableHeaderRow);
  sheet.setFrozenColumns(2);
}

function buildDiarioSheet(courseData, diarioSheetName, courseName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(diarioSheetName);

  const props = PropertiesService.getDocumentProperties();
  const propKey = `DIARIO_NOTES_${courseName}`;
  let savedNotes = {};

  try {
    savedNotes = JSON.parse(props.getProperty(propKey) || '{}');
  } catch (err) {
    savedNotes = {};
  }

  if (sheet && sheet.getLastRow() >= 5) {
    const existingRows = sheet.getLastRow() - 4;
    const lastCol = sheet.getLastColumn();
    if (lastCol >= 11) {
      const titleCol = lastCol >= 15 ? 4 : 3;
      const noteCol  = lastCol >= 15 ? 15 : 11;
      const existingTitles = sheet.getRange(5, titleCol, existingRows, 1).getDisplayValues();
      const existingNotes  = sheet.getRange(5, noteCol, existingRows, 1).getDisplayValues();

      existingTitles.forEach((tRow, idx) => {
        const titleKey = String(tRow[0] || '').trim();
        const noteVal  = String(existingNotes[idx][0] || '').trim();
        if (titleKey) {
          if (noteVal) {
            savedNotes[titleKey] = noteVal;
          } else {
            delete savedNotes[titleKey];
          }
        }
      });
      props.setProperty(propKey, JSON.stringify(savedNotes));
    }
  }

  if (!sheet) {
    sheet = ss.insertSheet(diarioSheetName);
  }
  sheet.clear();

  const { students, assignments, gradesMap } = courseData;
  const totalStudents = students.length;

  if (!assignments || assignments.length === 0) {
    sheet.getRange('A1').setValue('No hay actividades registradas en este curso.');
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');

  sheet.getRange('A1').setValue(`DIARIO DE AULA — ${courseName.toUpperCase()}`)
    .setFontWeight('bold').setFontSize(12).setFontColor('#1a73e8');
  sheet.getRange('A2').setValue(`Actividades: ${assignments.length}  |  Alumnado: ${totalStudents}  |  Actualizado: ${todayStr}`)
    .setFontSize(9).setFontColor('#5f6368');

  sheet.getRange(3, 11)
    .setValue('💡 [Ritmo] · [Dudas] · [Plazo] · [Incidencia] · [Adaptación] · [Mejora]')
    .setFontSize(8)
    .setFontStyle('italic')
    .setFontColor('#7f6000')
    .setBackground('#fef7e0')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(true, true, false, true, false, false, '#f9ab00', SpreadsheetApp.BorderStyle.SOLID);

  const headerRowIdx = 4;
  const headers = [
    '#',
    'Fechas\n(Creac. / Entr.)',
    'Actividad / Tarea\n(Enlace Classroom)',
    'Tipo',
    'RA / Criterios',
    'Pts',
    'Entregas\n(Eval | 0 | -)',
    'Media\n(0-10)',
    '% Aprob.\n(≥ 5)',
    'Valoración',
    'Notas / Observaciones de Clase'
  ];

  const rows = [headers];

  assignments.forEach((a, idx) => {
    const createdStr = a.creationDateRaw || formatCreationDate(a.creationTime);
    const dueStr = a.dueDateRaw || formatDueDate(a.dueDate);
    const datesCombined = dueStr !== '-' ? `C: ${createdStr}\nE: ${dueStr}` : `C: ${createdStr}`;

    let taskType = 'Evaluable';
    if (a.isNotebookSummary) {
      taskType = 'Cuaderno (Tot)';
    } else if (a.isNotebookItem) {
      taskType = 'Cuaderno';
    }

    const linkedTitle = a.alternateLink
      ? `=HYPERLINK("${a.alternateLink}"; "${a.cleanTitle.replace(/"/g, '""')}")`
      : a.cleanTitle;

    const raPart = (a.raList && a.raList.length > 0) ? a.raList.join(', ') : '';
    const critPart = (a.criteriaText && a.criteriaText !== '-') ? a.criteriaText : '';
    let curriculumCombined = '-';
    if (raPart && critPart) {
      curriculumCombined = `${raPart}\n(${critPart})`;
    } else if (critPart) {
      curriculumCombined = critPart;
    }

    const maxPts = typeof a.maxPoints === 'number' && a.maxPoints > 0 ? a.maxPoints : null;

    let gradedCount = 0;
    let zeroCount = 0;
    let ungradedCount = 0;
    let normSum = 0;
    let passedCount = 0;

    students.forEach(student => {
      const g = gradesMap[`${a.id}_${student.id}`];
      if (typeof g === 'number') {
        gradedCount++;
        if (g === 0) zeroCount++;
        if (maxPts) {
          const norm = (g / maxPts) * 10;
          normSum += norm;
          if (norm >= 5) passedCount++;
        }
      } else {
        ungradedCount++;
      }
    });

    const deliverySummary = `${gradedCount} | ${zeroCount} | ${ungradedCount}`;
    const classAvg = (gradedCount > 0 && maxPts) ? Number((normSum / gradedCount).toFixed(2)) : '-';
    const passRate = (gradedCount > 0 && maxPts) ? Number((passedCount / gradedCount).toFixed(4)) : '-';

    let statusLabel = 'Sin calificar';
    if (typeof classAvg === 'number') {
      if (classAvg >= 7) {
        statusLabel = 'Alto';
      } else if (classAvg >= 5) {
        statusLabel = 'Adecuado';
      } else {
        statusLabel = 'Refuerzo';
      }
    }

    const savedTeacherNote = savedNotes[a.cleanTitle.trim()] || '';

    rows.push([
      idx + 1,
      datesCombined,
      linkedTitle,
      taskType,
      curriculumCombined,
      maxPts ?? '-',
      deliverySummary,
      classAvg,
      passRate,
      statusLabel,
      savedTeacherNote
    ]);
  });

  const numRows = rows.length;
  const numCols = headers.length;
  sheet.getRange(headerRowIdx, 1, numRows, numCols).setValues(rows);

  sheet.getRange(headerRowIdx, 1, 1, numCols - 1)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
    .setBackground('#1a73e8').setFontColor('#ffffff').setFontSize(9);

  sheet.getRange(headerRowIdx, 11)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
    .setBackground('#f9ab00').setFontColor('#202124').setFontSize(9)
    .setNote(
      'GUÍA RÁPIDA DE OBSERVACIONES DOCENTES (Se guardan automáticamente al actualizar):\n\n' +
      '• [Ritmo]: ¿Se completó en el tiempo previsto o hizo falta una sesión extra?\n' +
      '• [Dudas]: Conceptos, comandos o pasos donde se atascó la mayoría.\n' +
      '• [Plazo]: Cambios de fecha límite, entregas tardías o repescas.\n' +
      '• [Incidencia]: Fallos de red/equipos, faltas masivas, actividades complementarias.\n' +
      '• [Adaptación]: Alumnado con adaptación, apoyo individual o tareas de ampliación.\n' +
      '• [Mejora]: Ajustes de enunciado, dificultad o material para el próximo curso.'
    );

  if (numRows > 1) {
    const dataRows = numRows - 1;
    const firstDataRow = headerRowIdx + 1;

    sheet.getRange(firstDataRow, 1, dataRows, 1).setHorizontalAlignment('center').setFontSize(9);
    sheet.getRange(firstDataRow, 2, dataRows, 1).setHorizontalAlignment('center').setFontSize(8).setFontColor('#5f6368');
    sheet.getRange(firstDataRow, 3, dataRows, 1).setFontWeight('bold').setWrap(true).setFontSize(9);
    sheet.getRange(firstDataRow, 4, dataRows, 4).setHorizontalAlignment('center').setWrap(true).setFontSize(8.5);
    sheet.getRange(firstDataRow, 6, dataRows, 1).setNumberFormat('0.##');

    const avgRange = sheet.getRange(firstDataRow, 8, dataRows, 1);
    avgRange.setNumberFormat('0.00').setHorizontalAlignment('center').setFontWeight('bold').setFontSize(9.5);

    const passRange = sheet.getRange(firstDataRow, 9, dataRows, 1);
    passRange.setNumberFormat('0%').setHorizontalAlignment('center').setFontSize(9);

    const statusRange = sheet.getRange(firstDataRow, 10, dataRows, 1);
    statusRange.setHorizontalAlignment('center').setFontWeight('bold').setFontSize(9);

    const notesRange = sheet.getRange(firstDataRow, 11, dataRows, 1);
    notesRange
      .setBackground('#fffdf5')
      .setFontColor('#202124')
      .setWrap(true)
      .setFontSize(9);

    sheet.getRange(firstDataRow, 1, dataRows, numCols).setVerticalAlignment('middle');

    assignments.forEach((a, idx) => {
      const r = firstDataRow + idx;
      if (a.isNotebookItem) {
        sheet.getRange(r, 4).setBackground('#f8f1ff').setFontColor('#7627bb');
      } else if (a.isNotebookSummary) {
        sheet.getRange(r, 1, 1, numCols - 1).setBackground('#faf5ff');
        sheet.getRange(r, 4).setBackground('#e8d5fc').setFontColor('#5c1699').setFontWeight('bold');
      }
    });

    const cfRules = [
      SpreadsheetApp.newConditionalFormatRule()
        .whenNumberLessThan(5)
        .setBackground('#fce8e6').setFontColor('#c5221f')
        .setRanges([avgRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenNumberGreaterThanOrEqualTo(5)
        .setBackground('#e6f4ea').setFontColor('#137333')
        .setRanges([avgRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo('Refuerzo')
        .setBackground('#fce8e6').setFontColor('#c5221f')
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo('Alto')
        .setBackground('#e6f4ea').setFontColor('#137333')
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo('Adecuado')
        .setBackground('#fef7e0').setFontColor('#b06000')
        .setRanges([statusRange]).build()
    ];
    sheet.setConditionalFormatRules(cfRules);
  }

  sheet.getRange(headerRowIdx, 1, numRows, numCols)
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  const colWidths = [
    34,  // 1: #
    96,  // 2: Fechas (Creac. / Entr.)
    210, // 3: Actividad / Tarea
    82,  // 4: Tipo
    105, // 5: RA / Criterios
    44,  // 6: Pts
    86,  // 7: Entregas (Eval | 0 | -)
    58,  // 8: Media
    58,  // 9: % Aprob.
    76,  // 10: Valoración
    280  // 11: Notas / Observaciones de Clase
  ];
  colWidths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w));

  sheet.setRowHeight(3, 28);
  sheet.setRowHeight(headerRowIdx, 34);
  if (numRows > 1) {
    sheet.autoResizeRows(headerRowIdx + 1, numRows - 1);
  }

  sheet.setFrozenRows(headerRowIdx);
  sheet.setFrozenColumns(3);
}

function buildRecoverySheet(courseData, structure, configSheetName, recoverySheetName, isEsoBach = false) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(recoverySheetName) || ss.insertSheet(recoverySheetName);
  sheet.clear();

  const { students, assignments, gradesMap, submissionLinksMap = {} } = courseData;

  const configSheet = ss.getSheetByName(configSheetName);
  const critWeights = {};
  const raDescriptions = {};

  if (configSheet && configSheet.getLastRow() > 1) {
    const cfgData = configSheet.getDataRange().getValues();
    const cfgDisplay = configSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < cfgData.length; i++) {
      const critCode = String(cfgDisplay[i][1] || '').trim();
      const critW    = cfgData[i][3];
      const raCode   = String(cfgDisplay[i][5] || '').trim();
      const raDesc   = String(cfgData[i][6] || '').trim();

      if (critCode && typeof critW === 'number') {
        critWeights[critCode] = critW;
      }
      if (raCode && !raCode.startsWith('TOTAL') && raDesc) {
        raDescriptions[raCode] = raDesc;
      }
    }
  }

  const allCriteria = structure.flatMap(s => s.criteria);
  const tasksPerCriterion = {};
  allCriteria.forEach(crit => {
    tasksPerCriterion[crit] = assignments.filter(
      a => a.criteriaList.includes(crit) && typeof a.maxPoints === 'number' && a.maxPoints > 0
    ).length;
  });

  const evaluationUnits = isEsoBach
    ? [{ ra: 'NOTA GLOBAL CURSO', criteria: allCriteria, isGlobalCourse: true }]
    : structure.map(s => ({ ...s, isGlobalCourse: false }));

  const studentHeaders = [
    'Alumno',
    isEsoBach ? 'Ámbito Suspenso' : 'RA Suspenso',
    isEsoBach ? 'Nota Actual Curso' : 'Nota Actual RA',
    'Puntos Faltan (para 5)',
    '#1 Tarea Mayor Impacto',
    'Nota Actual Tarea #1',
    isEsoBach ? 'Subida Máx. Nota Final (#1)' : 'Subida Máx. RA (#1)',
    '#2 Segunda Tarea Impacto',
    'Nota Actual Tarea #2',
    isEsoBach ? 'Subida Máx. Nota Final (#2)' : 'Subida Máx. RA (#2)'
  ];

  const studentRows = [studentHeaders];
  const classTaskStats = {};

  students.forEach(student => {
    evaluationUnits.forEach(unit => {
      let activeWeightSum = 0;
      let weightedScoreSum = 0;

      unit.criteria.forEach(crit => {
        const critTasks = assignments.filter(
          a => a.criteriaList.includes(crit) && typeof a.maxPoints === 'number' && a.maxPoints > 0
        );
        const validGrades = critTasks
          .map(a => gradesMap[`${a.id}_${student.id}`])
          .filter(g => typeof g === 'number');

        if (validGrades.length > 0) {
          const normSum = critTasks.reduce((acc, a) => {
            const g = gradesMap[`${a.id}_${student.id}`];
            return typeof g === 'number' ? acc + (g / a.maxPoints) * 10 : acc;
          }, 0);
          const avg = normSum / validGrades.length;
          const w = isEsoBach ? 1 : (critWeights[crit] ?? (1 / unit.criteria.length));

          weightedScoreSum += avg * w;
          activeWeightSum += w;
        }
      });

      if (activeWeightSum === 0) return;

      const currentGrade = weightedScoreSum / activeWeightSum;
      if (currentGrade >= 5) return;

      const pointsNeeded = Math.max(0, 5 - currentGrade);

      const unitAssignments = assignments.filter(a => {
        const matchesScope = unit.isGlobalCourse
          ? a.criteriaList.length > 0
          : a.raList.includes(unit.ra);
        return matchesScope
          && typeof a.maxPoints === 'number'
          && a.maxPoints > 0
          && a.isRecoverable !== false;
      });

      const rankedTasks = unitAssignments.map(task => {
        const rawGrade = gradesMap[`${task.id}_${student.id}`];
        const isGraded = typeof rawGrade === 'number';
        const currentNormGrade = isGraded ? (rawGrade / task.maxPoints) * 10 : 0;
        const lostPointsOnTask = Math.max(0, 10 - currentNormGrade);

        let gradeGain = 0;
        task.criteriaList.forEach(crit => {
          if (!unit.criteria.includes(crit)) return;
          const nTasks = tasksPerCriterion[crit] || 1;
          const critWeight = isEsoBach ? 1 : (critWeights[crit] ?? (1 / unit.criteria.length));
          const effectiveWeight = critWeight / activeWeightSum;
          gradeGain += (lostPointsOnTask / nTasks) * effectiveWeight;
        });

        const taskGeneralLink = task.alternateLink || '';
        const linkedTaskGeneralTitle = taskGeneralLink
          ? `=HYPERLINK("${taskGeneralLink}"; "${task.cleanTitle.replace(/"/g, '""')}")`
          : task.cleanTitle;

        if (gradeGain > 0.005) {
          const statKey = `${unit.ra}_${task.id}`;
          if (!classTaskStats[statKey]) {
            classTaskStats[statKey] = {
              ra: unit.isGlobalCourse ? (task.raList.join(', ') || 'GLOBAL') : unit.ra,
              taskTitle: linkedTaskGeneralTitle,
              criteriaText: task.criteriaText,
              affectedCount: 0,
              unsubmittedCount: 0,
              totalRaPointsGain: 0,
              directRescuesCount: 0
            };
          }
          const stat = classTaskStats[statKey];
          stat.affectedCount += 1;
          if (!isGraded) stat.unsubmittedCount += 1;
          stat.totalRaPointsGain += gradeGain;
          if (currentGrade + gradeGain >= 5.0) {
            stat.directRescuesCount += 1;
          }
        }

        const directLink = submissionLinksMap[`${task.id}_${student.id}`] || task.alternateLink || '';
        const linkedTitle = directLink
          ? `=HYPERLINK("${directLink}"; "${task.cleanTitle.replace(/"/g, '""')}")`
          : task.cleanTitle;

        return {
          title: linkedTitle,
          statusLabel: isGraded ? `${currentNormGrade.toFixed(2).replace('.', ',')} / 10` : 'Sin entregar (0)',
          raGain: gradeGain
        };
      })
      .filter(t => t.raGain > 0.005)
      .sort((a, b) => b.raGain - a.raGain);

      const top1 = rankedTasks[0] || { title: '-', statusLabel: '-', raGain: 0 };
      const top2 = rankedTasks[1] || { title: '-', statusLabel: '-', raGain: 0 };

      const scopeLabel = (!unit.isGlobalCourse && raDescriptions[unit.ra])
        ? `${unit.ra} - ${raDescriptions[unit.ra]}`
        : unit.ra;

      studentRows.push([
        student.displayName,
        scopeLabel,
        Number(currentGrade.toFixed(2)),
        Number(pointsNeeded.toFixed(2)),
        top1.title,
        top1.statusLabel,
        top1.raGain > 0 ? `+${top1.raGain.toFixed(2).replace('.', ',')} pts` : '-',
        top2.title,
        top2.statusLabel,
        top2.raGain > 0 ? `+${top2.raGain.toFixed(2).replace('.', ',')} pts` : '-'
      ]);
    });
  });

  if (studentRows.length === 1) {
    sheet.getRange('A1').setValue(
      isEsoBach
        ? '¡Enhorabuena! Ningún alumno tiene la asignatura suspensa (< 5,00) actualmente.'
        : '¡Enhorabuena! Ningún alumno tiene Resultados de Aprendizaje suspensos (< 5,00) actualmente.'
    );
    sheet.getRange('A1').setFontWeight('bold').setFontColor('#137333');
    return;
  }

  const sNumRows = studentRows.length;
  const sNumCols = studentHeaders.length;
  sheet.getRange(1, 1, sNumRows, sNumCols).setValues(studentRows);

  sheet.getRange(1, 1, 1, sNumCols).setFontWeight('bold').setBackground('#fce8e6').setFontColor('#c5221f').setWrap(true);
  sheet.getRange(2, 2, sNumRows - 1, 1).setWrap(true);
  sheet.getRange(2, 3, sNumRows - 1, 2).setHorizontalAlignment('center').setNumberFormat('0.00');
  sheet.getRange(2, 6, sNumRows - 1, 2).setHorizontalAlignment('center');
  sheet.getRange(2, 9, sNumRows - 1, 2).setHorizontalAlignment('center');

  sheet.getRange(2, 5, sNumRows - 1, 1).setFontWeight('bold');
  sheet.getRange(2, 7, sNumRows - 1, 1).setFontWeight('bold').setFontColor('#137333').setBackground('#e6f4ea');
  sheet.getRange(2, 10, sNumRows - 1, 1).setFontColor('#1a73e8');

  applyGradeColorRules(sheet, sheet.getRange(2, 3, sNumRows - 1, 1));

  const classSummaryList = Object.values(classTaskStats).sort((a, b) => {
    if (b.directRescuesCount !== a.directRescuesCount) {
      return b.directRescuesCount - a.directRescuesCount;
    }
    return b.totalRaPointsGain - a.totalRaPointsGain;
  });

  const section2StartRow = sNumRows + 3;

  sheet.getRange(section2StartRow, 1)
    .setValue('IMPACTO GLOBAL EN CLASE (Tareas recuperables más rentables para levantar suspensos)')
    .setFontWeight('bold')
    .setFontSize(11)
    .setFontColor('#1a73e8');

  const classHeaders = [
    'Ranking',
    isEsoBach ? 'CE' : 'RA',
    'Criterios',
    'Tarea',
    'Suspensos Afectados',
    'Sin Entregar (0)',
    isEsoBach ? 'Rescates Directos (Aprobarían Curso)' : 'Rescates Directos (Aprobarían RA)',
    'Media Subida / Alumno',
    'Impacto Total Clase'
  ];

  const classRows = [classHeaders];
  classSummaryList.forEach((stat, idx) => {
    const avgGain = stat.affectedCount > 0 ? stat.totalRaPointsGain / stat.affectedCount : 0;
    const raLabel = (!isEsoBach && raDescriptions[stat.ra])
      ? `${stat.ra} - ${raDescriptions[stat.ra]}`
      : stat.ra;

    classRows.push([
      `#${idx + 1}`,
      raLabel,
      stat.criteriaText,
      stat.taskTitle,
      stat.affectedCount,
      stat.unsubmittedCount,
      stat.directRescuesCount,
      `+${avgGain.toFixed(2).replace('.', ',')} pts`,
      `+${stat.totalRaPointsGain.toFixed(2).replace('.', ',')} pts`
    ]);
  });

  const cHeaderRow = section2StartRow + 1;
  const cNumRows = classRows.length;
  const cNumCols = classHeaders.length;

  sheet.getRange(cHeaderRow + 1, 3, Math.max(cNumRows - 1, 1), 1).setNumberFormat('@STRING@');
  sheet.getRange(cHeaderRow, 1, cNumRows, cNumCols).setValues(classRows);

  sheet.getRange(cHeaderRow, 1, 1, cNumCols)
    .setFontWeight('bold')
    .setBackground('#e8f0fe')
    .setFontColor('#1a73e8')
    .setWrap(true);

  if (cNumRows > 1) {
    const cDataRows = cNumRows - 1;
    sheet.getRange(cHeaderRow + 1, 1, cDataRows, 1).setHorizontalAlignment('center');
    sheet.getRange(cHeaderRow + 1, 2, cDataRows, 1).setWrap(true);
    sheet.getRange(cHeaderRow + 1, 3, cDataRows, 1).setHorizontalAlignment('center');
    sheet.getRange(cHeaderRow + 1, 4, cDataRows, 1).setFontWeight('bold').setWrap(true);
    sheet.getRange(cHeaderRow + 1, 5, cDataRows, 5).setHorizontalAlignment('center');

    sheet.getRange(cHeaderRow + 1, 7, cDataRows, 1)
      .setFontWeight('bold')
      .setBackground('#e6f4ea')
      .setFontColor('#137333');
    sheet.getRange(cHeaderRow + 1, 9, cDataRows, 1)
      .setFontWeight('bold')
      .setFontColor('#174ea6');
  }

  const maxCols = Math.max(sNumCols, cNumCols);
  if (maxCols > 2) {
    sheet.autoResizeColumns(3, maxCols - 2);
  }

  sheet.setColumnWidth(1, 185);
  sheet.setColumnWidth(2, 165);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(5, 220);
  sheet.setColumnWidth(8, 220);

  sheet.getRange(2, 1, sNumRows - 1, 1).setWrap(true);
  sheet.getRange(2, 5, sNumRows - 1, 1).setWrap(true);
  sheet.getRange(2, 8, sNumRows - 1, 1).setWrap(true);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}
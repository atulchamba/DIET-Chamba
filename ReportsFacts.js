/**
 * ============================================================
 * REPORTS READING FROM "GradeFacts" INSTEAD OF THE ROLLUPS (ReportsFacts.js) - 2026-10-05 - OFF BY DEFAULT
 * ============================================================
 * getSubjectAveragesAcrossExams (ReportsCode.js) normally gets each Class's cells from the MarksRollup sheet (one School), a live Marks scan, or the
 * District Rich rollup (more than one Block). With the switch ON it takes them from the Block's formula sheet "GradeFacts" (FormulaFacts.js), which
 * Sheets recalculates by itself the moment a mark is entered - so the rollups need no refresh at all. If a Block has no GradeFacts sheet, or reading it
 * fails, that class silently falls back to the old route, so switching ON can never break a report.
 *
 * Known gaps while ON (GradeFacts is aggregated, it holds no student rows): named low / top performer lists are empty and "appeared" counts for Class
 * Strength are empty. They are the next step (read from the one School's own Marks rows).
 *
 *   setReportsUseFactsOn()  / setReportsUseFactsOff()  / showReportsUseFacts()   - this file, run from the editor
 * ============================================================
 */

const REPORTS_USE_FACTS_PROP_ = 'REPORTS_USE_FACTS';

function useFactsForReports_() {
  try { return PropertiesService.getScriptProperties().getProperty(REPORTS_USE_FACTS_PROP_) === '1'; } catch (e) { return false; }
}

/** Cells for `classNum` over `targetCodes` (any number of Schools, one or more Blocks) from GradeFacts, in the shape computeSubjectAverageCellsForSchools_ returns; null if unavailable (caller falls back). */
function factsResultForSchools_(targetCodes, classNum) {
  try {
    const byBlock = {};
    targetCodes.forEach(function (code) {
      const block = String(getSchoolMeta_(code).block || ''); // Markscode.js
      (byBlock[block] = byBlock[block] || []).push(code);
    });
    const merged = { dataByExamId: {}, appearedByExamSection: {}, subjectNames: [] };
    const names = {};
    const blocks = Object.keys(byBlock);
    for (let i = 0; i < blocks.length; i++) {
      const codes = byBlock[blocks[i]];
      const ss = getDataSpreadsheetForSchool_(codes[0]); // Markscode.js
      if (!ss.getSheetByName(FACTS_SHEET_)) return null; // FormulaFacts.js - this Block has no GradeFacts yet
      const r = readFactsResultForClass_(ss, classNum, codes); // FormulaFacts.js
      Object.keys(r.dataByExamId).forEach(function (examId) {
        if (!merged.dataByExamId[examId]) merged.dataByExamId[examId] = {};
        Object.keys(r.dataByExamId[examId]).forEach(function (subject) {
          const bySection = r.dataByExamId[examId][subject];
          if (!merged.dataByExamId[examId][subject]) merged.dataByExamId[examId][subject] = {};
          Object.keys(bySection).forEach(function (section) {
            const have = merged.dataByExamId[examId][subject][section];
            if (!have) merged.dataByExamId[examId][subject][section] = bySection[section];
            else mergeFullCellInto_(have, bySection[section]); // ReportsCode.js
          });
        });
      });
      Object.keys(r.appearedByExamSection).forEach(function (examId) { if (!merged.appearedByExamSection[examId]) merged.appearedByExamSection[examId] = {}; });
      r.subjectNames.forEach(function (n) { names[n] = true; });
    }
    merged.subjectNames = Object.keys(names).sort();
    return merged;
  } catch (e) {
    Logger.log('[REPORTS FACTS] class ' + classNum + ' - falling back to the rollup route: ' + e);
    return null;
  }
}

function setReportsUseFactsOn()  { requireEditorContext_(); PropertiesService.getScriptProperties().setProperty(REPORTS_USE_FACTS_PROP_, '1'); clearAllCaches_(); Logger.log('[REPORTS FACTS] ON - getSubjectAveragesAcrossExams now reads GradeFacts where a Block has it (report caches cleared).'); } // Utilities.js
function setReportsUseFactsOff() { requireEditorContext_(); PropertiesService.getScriptProperties().deleteProperty(REPORTS_USE_FACTS_PROP_); clearAllCaches_(); Logger.log('[REPORTS FACTS] OFF - the reports use the rollups / live scan again (report caches cleared).'); }
function showReportsUseFacts()   { requireEditorContext_(); Logger.log('[REPORTS FACTS] switch is ' + (useFactsForReports_() ? 'ON' : 'OFF') + '.'); }

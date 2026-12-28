// Deklaracje dla `npm run check` (TypeScript sprawdza JS, nic nie trafia do apki).
// shortcut: moduły dzielą się przez window.* i biblioteki z <script> bez typów, więc są `any`;
// gdy jakiś moduł dostanie typy, dopisz go tu konkretnie.
interface Window { [key: string]: any }
declare var XLSX: any;
declare var JSZip: any;
declare var LanguageModel: any;
// Globalne funkcje/obiekty z innych plików app/*.js (osobne <script>), których TS nie widzi.
declare var FormulaEngine: any;
declare var SwbNumberFormat: any;
declare var SwbFormulaBackend: any;
declare var swbLayout: any;
declare var buildRowsCore: any;
declare var isDateFormatCode: any;
declare var dateToExcelSerial: any;
declare var zipWriteUtf8Xml: any;
declare var require: any;
interface Navigator { standalone?: boolean; deviceMemory?: number; userAgentData?: any }
declare var SimilarNames: any;
declare var swbKeyBar: any;
declare var swbSheetOps: any;
declare var swbRowOps: any;
declare var swbCfRules: any;
declare var buildPatchedXlsx: any;
declare var swbGrow: any;
declare var SwbAnon: any;
declare var SwbAnonTools: any;
declare var decodeXmlEntitiesSimple: any;
declare var escapeXmlText: any;
declare var sanitizeXmlText: any;
declare var resolveSheetPaths: any;
declare var ctRemoveOverride: any;
declare var forceRecalcOnLoad: any;
declare var dropCalcChain: any;
declare var parseRelsList: any;
declare var resolvePartPath: any;
declare var removeLegacyDrawing: any;
declare var relsRemove: any;
declare var swbExcelFontStack: any;
declare var swbIsKnownExcelFont: any;
declare var swbExcelMonthDate: any;
interface HTMLTableRowElement { _swbRow?: any; _swbMatched?: any; _swbSelectedCol?: any; _swbCf?: any }
declare var SwbEntryCore: any;
declare var SwbReportLayout: any;
declare var SwbTableStructure: any;
declare var SPREADSHEETML_NS: string;
declare var OOXML_REL_NS: string;
declare var patchCommentsXml: any;
declare var patchVmlXml: any;
declare var SwbQuickWheel: any;
// Stan aplikacji z core.js i undo.js. Pola znane z góry są nazwane, reszta jest `any`, ale samo `null` (nie ma pliku) tsc widzi.
interface SwbWorkbook { SheetNames: string[]; Sheets: Record<string, any>; Props?: any; Workbook?: any; [key: string]: any }
interface SwbDisplayModel { mode: string; headers: any[]; rows: any[]; [key: string]: any }
interface SwbCellRef { rowKey: string; colIndex0: number; rows?: Set<string> | null }
interface SwbUndoChange { cellRef: string; rowIndex0: number; col: number; absCol?: number; auto?: boolean; snap: any }
interface SwbUndoStep {
  workbook: SwbWorkbook | null; sheet: string; changes: SwbUndoChange[];
  seen?: Set<string>; rowMap?: Map<number, any> | null; group?: SwbUndoStep[]; pair?: SwbUndoStep;
  auto?: boolean; viewCols?: number; viewColsBack?: number; [key: string]: any;
}
// Czyszczenie śladów, które czeka na zapis po anonimizacji „w otwartym pliku” (anonymize-ui.js); `prev` = wcześniejszy przebieg.
interface SwbAnonCleanup { session: any; opts: any; file: number; headerCells?: any; protectedCells?: any; prev: SwbAnonCleanup | null; restored?: boolean; said?: string }

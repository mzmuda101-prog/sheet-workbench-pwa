// Deklaracje dla `npm run check` (TypeScript sprawdza JS, nic nie trafia do apki).
// shortcut: moduły dzielą się przez window.* i biblioteki z <script> bez typów, więc są `any`;
// gdy jakiś moduł dostanie typy, dopisz go tu konkretnie.
interface Window { [key: string]: any }
declare var XLSX: any;
declare var JSZip: any;
declare var LanguageModel: any;
// Globalne funkcje/obiekty z innych plików app/*.js (osobne <script>), których TS nie widzi.
declare var FormulaEngine: any;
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
declare var buildPatchedXlsx: any;
declare var swbGrow: any;

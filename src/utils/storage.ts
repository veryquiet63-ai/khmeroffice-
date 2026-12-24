import type { OfficeDocument, PresentationData, WorkbookData } from '../types/office';

const DB_NAME = 'khmer_office_2026_db';
const DB_VERSION = 1;
const STORE_NAME = 'documents';

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function listStoredDocuments(): Promise<OfficeDocument[]> {
  try {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.getAll();
      req.onsuccess = () => {
        const docs = (req.result as OfficeDocument[]) || [];
        docs.sort((a, b) => b.updatedAt - a.updatedAt);
        resolve(docs);
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    return [];
  }
}

export async function saveStoredDocument(doc: OfficeDocument): Promise<void> {
  try {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put(doc);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // Gracefully skip if storage is unavailable
  }
}

export async function deleteStoredDocument(id: string): Promise<void> {
  try {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // Ignore
  }
}

export function createSampleBudgetWorkbook(): WorkbookData {
  const rows: (string | number | boolean | null)[][] = [
    ['ល.រ', 'បរិយាយ', 'ប្រភេទ', 'ផែនការ (៛)', 'ជាក់ស្តែង (៛)', 'គម្លាត (៛)', 'ស្ថានភាព'],
    [1, 'ប្រាក់ខែគោល', 'ចំណូល', 2400000, 2400000, '=E2-D2', '=IF(E2>=D2,"ល្អ","ត្រូវពិនិត្យ")'],
    [2, 'ចំណូលបន្ថែម', 'ចំណូល', 600000, 750000, '=E3-D3', '=IF(E3>=D3,"លើសផែនការ","ទាប")'],
    [3, 'ថ្លៃជួលផ្ទះ', 'ចំណាយ', 600000, 600000, '=D4-E4', '=IF(E4<=D4,"សមស្រប","លើស")'],
    [4, 'អាហារ និងធ្វើដំណើរ', 'ចំណាយ', 500000, 460000, '=D5-E5', '=IF(E5<=D5,"សមស្រប","លើស")'],
    [5, 'ទឹក ភ្លើង និងអ៊ីនធឺណិត', 'ចំណាយ', 220000, 205000, '=D6-E6', '=IF(E6<=D6,"សមស្រប","លើស")'],
    [6, 'ការអប់រំ និងសៀវភៅ', 'ចំណាយ', 180000, 150000, '=D7-E7', '=IF(E7<=D7,"សមស្រប","លើស")'],
    [null, 'សរុបចំណូល', null, '=SUMIF(C2:C7,"ចំណូល",D2:D7)', '=SUMIF(C2:C7,"ចំណូល",E2:E7)', '=E8-D8', null],
    [null, 'សរុបចំណាយ', null, '=SUMIF(C2:C7,"ចំណាយ",D2:D7)', '=SUMIF(C2:C7,"ចំណាយ",E2:E7)', '=D9-E9', null],
    [null, 'សមតុល្យសល់', null, '=D8-D9', '=E8-E9', '=E10-D10', '=IF(E10>0,"ចំណេញ","ខាត")'],
    [null, 'មធ្យមភាគចំណាយ', null, '=AVERAGEIF(C2:C7,"ចំណាយ",D2:D7)', '=AVERAGEIF(C2:C7,"ចំណាយ",E2:E7)', null, null],
  ];

  const styles: Record<string, Record<string, unknown>> = {};
  for (let c = 0; c < 7; c++) {
    styles[`0,${c}`] = { bold: true, color: '#FFFFFF', bg: '#107C41', align: c === 1 ? 'left' : 'center', border: true };
  }
  for (let r = 1; r <= 10; r++) {
    for (let c = 0; c < 7; c++) {
      const isMoney = c >= 3 && c <= 5;
      const isSummary = r >= 7;
      styles[`${r},${c}`] = {
        bold: isSummary && (c === 1 || c === 4),
        bg: r === 9 ? '#E8F5E9' : r >= 7 ? '#F3F4F6' : '#FFFFFF',
        color: r === 9 && c === 4 ? '#0B5A2F' : '#111827',
        align: c === 0 || c === 2 || c === 6 ? 'center' : isMoney ? 'right' : 'left',
        border: true,
        numFmt: isMoney ? '#,##0" ៛"' : undefined,
      };
    }
  }

  // Pad to 35 rows x 14 cols
  while (rows.length < 35) rows.push(new Array(14).fill(null));
  for (const row of rows) {
    while (row.length < 14) row.push(null);
  }

  const summaryRows: (string | number | boolean | null)[][] = [
    ['សង្ខេបប្រចាំខែ', 'តម្លៃ (៛)', 'ភាគរយ'],
    ['ចំណូលសរុប', "='បញ្ជីលម្អិត'!E8", '=B2/B2'],
    ['ចំណាយសរុប', "='បញ្ជីលម្អិត'!E9", '=B3/B2'],
    ['សន្សំសុទ្ធ', "='បញ្ជីលម្អិត'!E10", '=B4/B2'],
  ];
  while (summaryRows.length < 25) summaryRows.push(new Array(10).fill(null));
  for (const row of summaryRows) {
    while (row.length < 10) row.push(null);
  }

  return {
    activeSheetIdx: 0,
    sheets: [
      {
        name: 'បញ្ជីលម្អិត',
        rows,
        styles: styles as WorkbookData['sheets'][0]['styles'],
        merges: [],
        colWidths: [54, 210, 96, 130, 130, 120, 115, 100, 100, 100, 100, 100, 100, 100],
        rowHeights: new Array(35).fill(30),
        freezeRow: 1,
      },
      {
        name: 'សង្ខេប',
        rows: summaryRows,
        styles: {
          '0,0': { bold: true, color: '#FFFFFF', bg: '#185ABD', border: true },
          '0,1': { bold: true, color: '#FFFFFF', bg: '#185ABD', align: 'right', border: true },
          '0,2': { bold: true, color: '#FFFFFF', bg: '#185ABD', align: 'right', border: true },
          '1,0': { border: true }, '1,1': { border: true, align: 'right', numFmt: '#,##0" ៛"' }, '1,2': { border: true, align: 'right', numFmt: '0.0%' },
          '2,0': { border: true }, '2,1': { border: true, align: 'right', numFmt: '#,##0" ៛"' }, '2,2': { border: true, align: 'right', numFmt: '0.0%' },
          '3,0': { bold: true, bg: '#E8F5E9', border: true }, '3,1': { bold: true, bg: '#E8F5E9', align: 'right', numFmt: '#,##0" ៛"', border: true }, '3,2': { bold: true, bg: '#E8F5E9', align: 'right', numFmt: '0.0%', border: true },
        },
        merges: [],
        colWidths: [180, 140, 100, 100, 100, 100, 100, 100, 100, 100],
        rowHeights: new Array(25).fill(30),
        freezeRow: 1,
      },
    ],
  };
}

export function createSamplePresentation(): PresentationData {
  return {
    widthPx: 960,
    heightPx: 540,
    slides: [
      {
        id: 's-1',
        background: 'linear-gradient(135deg, #0F2C59 0%, #185ABD 60%, #2563EB 100%)',
        notes: 'ស្លាយបើកឆាកបទបង្ហាញ — ណែនាំអំពីគម្រោង',
        elements: [
          {
            id: 'e-1',
            kind: 'text',
            x: 8,
            y: 26,
            w: 84,
            h: 24,
            text: 'ខ្មែរ Office 2026',
            fontSize: 48,
            bold: true,
            color: '#FFFFFF',
            align: 'left',
          },
          {
            id: 'e-2',
            kind: 'text',
            x: 8,
            y: 50,
            w: 76,
            h: 22,
            text: 'ដំណោះស្រាយការិយាល័យទំនើប រក្សាទម្រង់ឯកសារដើម និងរូបមន្តពេញលេញ\nគាំទ្រ .docx · .xlsx · .pptx · .pdf លើកុំព្យូទ័រ និងទូរសព្ទ',
            fontSize: 21,
            color: '#E0ECFF',
            align: 'left',
          },
          {
            id: 'e-3',
            kind: 'shape',
            shapeType: 'rect',
            x: 8,
            y: 78,
            w: 22,
            h: 1.4,
            bg: '#FBBF24',
          },
        ],
      },
      {
        id: 's-2',
        background: '#FFFFFF',
        notes: 'ពន្យល់ពីសមត្ថភាពសំខាន់ៗនៃកម្មវិធី',
        elements: [
          {
            id: 'e-4',
            kind: 'text',
            x: 6,
            y: 9,
            w: 88,
            h: 14,
            text: 'មុខងារសំខាន់ៗ',
            fontSize: 34,
            bold: true,
            color: '#111827',
            align: 'left',
          },
          {
            id: 'e-5',
            kind: 'shape',
            shapeType: 'roundRect',
            x: 6,
            y: 28,
            w: 42,
            h: 26,
            bg: '#EFF6FF',
            borderColor: '#BFDBFE',
            borderRadius: 10,
            text: 'Word (.docx)\nបង្ហាញទ្រង់ទ្រាយដើម តារាង រូបភាព និងហត្ថលេខា',
            fontSize: 18,
            color: '#1E3A8A',
            align: 'left',
          },
          {
            id: 'e-6',
            kind: 'shape',
            shapeType: 'roundRect',
            x: 52,
            y: 28,
            w: 42,
            h: 26,
            bg: '#ECFDF5',
            borderColor: '#A7F3D0',
            borderRadius: 10,
            text: 'Excel (.xlsx / .csv)\nគណនារូបមន្ត 300+ មុខងារ ពហុសន្លឹក និង Merge',
            fontSize: 18,
            color: '#065F46',
            align: 'left',
          },
          {
            id: 'e-7',
            kind: 'shape',
            shapeType: 'roundRect',
            x: 6,
            y: 60,
            w: 42,
            h: 26,
            bg: '#FFF7ED',
            borderColor: '#FED7AA',
            borderRadius: 10,
            text: 'Slides (.pptx)\nអាន និងនាំចេញស្លាយពិត ទីតាំងប្រអប់អក្សរ និងរូបភាព',
            fontSize: 18,
            color: '#9A3412',
            align: 'left',
          },
          {
            id: 'e-8',
            kind: 'shape',
            shapeType: 'roundRect',
            x: 52,
            y: 60,
            w: 42,
            h: 26,
            bg: '#FEF2F2',
            borderColor: '#FECACA',
            borderRadius: 10,
            text: 'PDF Reader\nមើលច្បាស់លើទូរសព្ទ ស្វែងរកអត្ថបទ និងបោះហត្ថលេខា',
            fontSize: 18,
            color: '#991B1B',
            align: 'left',
          },
        ],
      },
    ],
  };
}

export const SAMPLE_OFFICIAL_LETTER_HTML = `<p style="text-align: center; font-family: 'Moul', serif; font-size: 16px; margin-bottom: 4px;">ព្រះរាជាណាចក្រកម្ពុជា</p>
<p style="text-align: center; font-family: 'Moul', serif; font-size: 14px; margin-bottom: 24px;">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
<h2 style="text-align: center; color: #185ABD; margin-bottom: 18px;">ពាក្យស្នើសុំច្បាប់ឈប់សម្រាក</h2>
<p style="text-indent: 28px;">ខ្ញុំបាទ/នាងខ្ញុំ ឈ្មោះ <b>សុខ វិបុល</b> តួនាទី <b>មន្ត្រីរដ្ឋបាល</b> សូមគោរពជូនលោកប្រធានមេត្តាជ្រាបថា៖</p>
<p style="text-indent: 28px;">ខ្ញុំបាទ/នាងខ្ញុំ សូមអនុញ្ញាតឈប់សម្រាកចំនួន <b>០២ ថ្ងៃ</b> ចាប់ពីថ្ងៃទី <b>២៤</b> ដល់ថ្ងៃទី <b>២៥</b> ខែធ្នូ ឆ្នាំ២០២៦ ដោយមានធុរៈផ្ទាល់ខ្លួននៅតាមខេត្ត។</p>
<p style="text-indent: 28px;">អាស្រ័យដូចបានជម្រាបជូនខាងលើ សូមលោកប្រធានមេត្តាពិនិត្យ និងអនុញ្ញាតដោយក្តីអនុគ្រោះ។</p>
<p style="margin-top: 28px;">សូមលោកប្រធានទទួលនូវការគោរពដ៏ខ្ពង់ខ្ពស់អំពីខ្ញុំ។</p>
<p style="margin-top: 32px; text-align: right;">រាជធានីភ្នំពេញ, ថ្ងៃទី២៣ ខែធ្នូ ឆ្នាំ២០២៦<br/><b>ហត្ថលេខាសាមីខ្លួន</b></p>`;

export const SAMPLE_REPORT_HTML = `<h1 style="text-align: center; color: #185ABD;">របាយការណ៍សង្ខេបការងារប្រចាំខែ</h1>
<p style="text-align: center; color: #4B5563; margin-bottom: 24px;">ខែធ្នូ ឆ្នាំ២០២៦ · នាយកដ្ឋានរដ្ឋបាល និងផែនការ</p>
<h2>១. លទ្ធផលសម្រេចបាន</h2>
<table>
  <thead>
    <tr>
      <th style="width: 60px; text-align: center;">ល.រ</th>
      <th>សកម្មភាពការងារ</th>
      <th style="width: 140px; text-align: center;">ស្ថានភាព</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td style="text-align: center;">1</td>
      <td>រៀបចំប្រព័ន្ធគ្រប់គ្រងឯកសារឌីជីថល និងទិន្នន័យ</td>
      <td style="text-align: center; color: #107C41;"><b>សម្រេច 100%</b></td>
    </tr>
    <tr>
      <td style="text-align: center;">2</td>
      <td>បូកសរុបតារាងចំណូលចំណាយប្រចាំត្រីមាសទី ៤</td>
      <td style="text-align: center; color: #107C41;"><b>សម្រេច 100%</b></td>
    </tr>
    <tr>
      <td style="text-align: center;">3</td>
      <td>រៀបចំកិច្ចប្រជុំផ្សព្វផ្សាយផែនការឆ្នាំ ២០២៧</td>
      <td style="text-align: center; color: #B45309;"><b>កំពុងដំណើរការ</b></td>
    </tr>
  </tbody>
</table>
<h2>២. ផែនការបន្ទាប់</h2>
<ul>
  <li>បន្តពង្រឹងគុណភាពឯកសារ និងភាពត្រឹមត្រូវនៃរបាយការណ៍ហិរញ្ញវត្ថុ</li>
  <li>បណ្តុះបណ្តាលក្រុមការងារលើការប្រើប្រាស់រូបមន្ត Excel កម្រិតខ្ពស់</li>
</ul>`;

export function createDefaultDocuments(): OfficeDocument[] {
  const now = Date.now();
  return [
    {
      id: 'sample-word-letter',
      kind: 'word',
      title: 'លិខិតស្នើសុំច្បាប់ឈប់សម្រាក',
      updatedAt: now - 1000 * 60 * 35,
      wordHtml: SAMPLE_OFFICIAL_LETTER_HTML,
      wordMode: 'editable',
    },
    {
      id: 'sample-excel-budget',
      kind: 'excel',
      title: 'តារាងចំណូលចំណាយប្រចាំខែ',
      updatedAt: now - 1000 * 60 * 60 * 5,
      workbook: createSampleBudgetWorkbook(),
    },
    {
      id: 'sample-ppt-intro',
      kind: 'ppt',
      title: 'បទបង្ហាញគម្រោង ខ្មែរ Office 2026',
      updatedAt: now - 1000 * 60 * 60 * 24 * 2,
      presentation: createSamplePresentation(),
    },
  ];
}

import * as XLSX from 'xlsx';
import type { ParsedCell, ParsedWorkbookData } from '../types/warehouse';

function makeCell(val: string | number): ParsedCell {
  if (typeof val === 'number') {
    return { raw: val, formatted: String(val), type: 'n' };
  }
  return { raw: val, formatted: val, type: 's' };
}

export function createSampleWorkbook(): ParsedWorkbookData {
  // Colunas A..T (índices 0..19): C=2 (Posição), L=11 (Quantidade), S=18 (Dia)
  const headers = [
    'ID_PALETE',     // A
    'DEPOSITO',      // B
    'POSICAO',       // C (Alvo)
    'SKU',           // D
    'DESCRICAO',     // E
    'LOTE',          // F
    'UOM',           // G
    'ZONA',          // H
    'RUA_ORIGEM',    // I
    'RESPONSAVEL',   // J
    'TURNO',         // K
    'QUANTIDADE',    // L (Alvo)
    'PESO_KG',       // M
    'STATUS',        // N
    'MOTIVO',        // O
    'PRIORIDADE',    // P
    'DOCA',          // Q
    'OBSERVACAO',    // R
    'DATA_SALDO',    // S (Alvo)
    'FILIAL',        // T
  ];

  const rawSamples: [string, string, string, number, string, string][] = [
    // Dia 19/11/2026
    ['SKU-1042', 'Caixa Master 24un', 'PICSHORT01', 140, 'Manhã', '19/11/2026'],
    ['SKU-2088', 'Fardo Bebida 12un', 'PICSHORT02', 95, 'Manhã', '19/11/2026'],
    ['SKU-3110', 'Display Promocional', 'PICSHORT03', 62, 'Tarde', '19/11/2026'],
    ['SKU-4401', 'Pallet Filme Stretch', 'SUBIDA01', 210, 'Manhã', '19/11/2026'],
    ['SKU-4405', 'Caixa Papelão P', 'SUBIDA02', 135, 'Tarde', '19/11/2026'],
    ['SKU-5510', 'Pack Higiene 6un', 'SUBIDAA', 78, 'Noite', '19/11/2026'],
    ['SKU-6102', 'Enlatados Mix', 'RUAA', 180, 'Manhã', '19/11/2026'],
    ['SKU-6108', 'Grãos 5kg Fardo', 'RUAB', 240, 'Manhã', '19/11/2026'],
    ['SKU-6115', 'Limpeza Concentrado', 'RUAC', 110, 'Tarde', '19/11/2026'],
    ['SKU-6120', 'Biscoitos Caixa 18un', 'RUAD', 65, 'Noite', '19/11/2026'],
    ['SKU-9001', 'Item Estocado Pulmão', 'PULMAO04', 520, 'Manhã', '19/11/2026'],

    // Dia 20/11/2026
    ['SKU-1042', 'Caixa Master 24un', 'PICSHORT01', 165, 'Manhã', '20/11/2026'],
    ['SKU-2088', 'Fardo Bebida 12un', 'PICSHORT02', 110, 'Manhã', '20/11/2026'],
    ['SKU-3110', 'Display Promocional', 'PICSHORT03', 48, 'Tarde', '20/11/2026'],
    ['SKU-3190', 'Kit Sazonal', 'PICSHORT04', 34, 'Noite', '20/11/2026'],
    ['SKU-4401', 'Pallet Filme Stretch', 'SUBIDA01', 190, 'Manhã', '20/11/2026'],
    ['SKU-4405', 'Caixa Papelão P', 'SUBIDA02', 152, 'Tarde', '20/11/2026'],
    ['SKU-5510', 'Pack Higiene 6un', 'SUBIDAA', 92, 'Noite', '20/11/2026'],
    ['SKU-6102', 'Enlatados Mix', 'RUAA', 155, 'Manhã', '20/11/2026'],
    ['SKU-6108', 'Grãos 5kg Fardo', 'RUAB', 268, 'Tarde', '20/11/2026'],
    ['SKU-6115', 'Limpeza Concentrado', 'RUAC', 142, 'Tarde', '20/11/2026'],
    ['SKU-6120', 'Biscoitos Caixa 18un', 'RUAD', 88, 'Noite', '20/11/2026'],
    ['SKU-9002', 'Doca Expedição', 'DOCA02', 310, 'Tarde', '20/11/2026'],

    // Dia 21/11/2026
    ['SKU-1042', 'Caixa Master 24un', 'PICSHORT01', 128, 'Manhã', '21/11/2026'],
    ['SKU-2088', 'Fardo Bebida 12un', 'PICSHORT02', 144, 'Tarde', '21/11/2026'],
    ['SKU-3110', 'Display Promocional', 'PICSHORT03', 75, 'Tarde', '21/11/2026'],
    ['SKU-3190', 'Kit Sazonal', 'PICSHORT04', 52, 'Noite', '21/11/2026'],
    ['SKU-4401', 'Pallet Filme Stretch', 'SUBIDA01', 235, 'Manhã', '21/11/2026'],
    ['SKU-4405', 'Caixa Papelão P', 'SUBIDA02', 118, 'Tarde', '21/11/2026'],
    ['SKU-5510', 'Pack Higiene 6un', 'SUBIDAA', 64, 'Noite', '21/11/2026'],
    ['SKU-5599', 'Pack Higiene 12un', 'SUBIDAB', 46, 'Noite', '21/11/2026'],
    ['SKU-6102', 'Enlatados Mix', 'RUAA', 196, 'Manhã', '21/11/2026'],
    ['SKU-6108', 'Grãos 5kg Fardo', 'RUAB', 215, 'Tarde', '21/11/2026'],
    ['SKU-6115', 'Limpeza Concentrado', 'RUAC', 129, 'Tarde', '21/11/2026'],
    ['SKU-6120', 'Biscoitos Caixa 18un', 'RUAD', 105, 'Noite', '21/11/2026'],

    // Dia 22/11/2026
    ['SKU-1042', 'Caixa Master 24un', 'PICSHORT01', 152, 'Manhã', '22/11/2026'],
    ['SKU-2088', 'Fardo Bebida 12un', 'PICSHORT02', 168, 'Manhã', '22/11/2026'],
    ['SKU-3110', 'Display Promocional', 'PICSHORT03', 89, 'Tarde', '22/11/2026'],
    ['SKU-3190', 'Kit Sazonal', 'PICSHORT04', 41, 'Noite', '22/11/2026'],
    ['SKU-4401', 'Pallet Filme Stretch', 'SUBIDA01', 260, 'Manhã', '22/11/2026'],
    ['SKU-4405', 'Caixa Papelão P', 'SUBIDA02', 142, 'Tarde', '22/11/2026'],
    ['SKU-5510', 'Pack Higiene 6un', 'SUBIDAA', 85, 'Noite', '22/11/2026'],
    ['SKU-5599', 'Pack Higiene 12un', 'SUBIDAB', 54, 'Noite', '22/11/2026'],
    ['SKU-6102', 'Enlatados Mix', 'RUAA', 224, 'Manhã', '22/11/2026'],
    ['SKU-6108', 'Grãos 5kg Fardo', 'RUAB', 198, 'Tarde', '22/11/2026'],
    ['SKU-6115', 'Limpeza Concentrado', 'RUAC', 162, 'Tarde', '22/11/2026'],
    ['SKU-6120', 'Biscoitos Caixa 18un', 'RUAD', 94, 'Noite', '22/11/2026'],

    // Dia 23/11/2026
    ['SKU-1042', 'Caixa Master 24un', 'PICSHORT01', 194, 'Manhã', '23/11/2026'],
    ['SKU-2088', 'Fardo Bebida 12un', 'PICSHORT02', 132, 'Manhã', '23/11/2026'],
    ['SKU-3110', 'Display Promocional', 'PICSHORT03', 108, 'Tarde', '23/11/2026'],
    ['SKU-3190', 'Kit Sazonal', 'PICSHORT04', 64, 'Noite', '23/11/2026'],
    ['SKU-4401', 'Pallet Filme Stretch', 'SUBIDA01', 218, 'Manhã', '23/11/2026'],
    ['SKU-4405', 'Caixa Papelão P', 'SUBIDA02', 164, 'Tarde', '23/11/2026'],
    ['SKU-5510', 'Pack Higiene 6un', 'SUBIDAA', 72, 'Noite', '23/11/2026'],
    ['SKU-5599', 'Pack Higiene 12un', 'SUBIDAB', 38, 'Noite', '23/11/2026'],
    ['SKU-6102', 'Enlatados Mix', 'RUAA', 248, 'Manhã', '23/11/2026'],
    ['SKU-6108', 'Grãos 5kg Fardo', 'RUAB', 176, 'Tarde', '23/11/2026'],
    ['SKU-6115', 'Limpeza Concentrado', 'RUAC', 184, 'Tarde', '23/11/2026'],
    ['SKU-6120', 'Biscoitos Caixa 18un', 'RUAD', 112, 'Noite', '23/11/2026'],
    ['SKU-9003', 'Conferência Stage', 'STAGE01', 190, 'Manhã', '23/11/2026'],
  ];

  const rows: ParsedCell[][] = [headers.map((h) => makeCell(h))];

  rawSamples.forEach(([sku, desc, pos, qty, turno, dateStr], idx) => {
    const row = Array.from({ length: 20 }, () => makeCell(''));
    row[0] = makeCell(`PLT-${String(1001 + idx)}`);
    row[1] = makeCell('CD-SP01');
    row[2] = makeCell(pos); // Coluna C
    row[3] = makeCell(sku);
    row[4] = makeCell(desc);
    row[5] = makeCell(`LT-${260 + idx}`);
    row[6] = makeCell('UN');
    row[7] = makeCell('TRANSITORIA');
    row[8] = makeCell('RECEBIMENTO');
    row[9] = makeCell('OPERADOR');
    row[10] = makeCell(turno);
    row[11] = makeCell(qty); // Coluna L
    row[12] = makeCell(Math.round(qty * 1.4));
    row[13] = makeCell('PENDENTE');
    row[14] = makeCell('MOVIMENTAÇÃO');
    row[15] = makeCell(qty > 200 ? 'ALTA' : 'NORMAL');
    row[16] = makeCell('D-01');
    row[17] = makeCell('Registro demonstrativo');
    row[18] = makeCell(dateStr); // Coluna S
    row[19] = makeCell('MATRIZ');
    rows.push(row);
  });

  return {
    fileName: 'exemplo_posicoes_transitorias.xlsx',
    fileSize: 18432,
    extension: 'xlsx',
    loadedAt: new Date().toISOString(),
    sheets: [
      {
        name: 'Posicoes_Transitorias',
        rowCount: rows.length,
        colCount: 20,
        rows,
        hasDetectedHeader: true,
      },
    ],
  };
}

export function downloadTemplateXlsx() {
  const sample = createSampleWorkbook();
  const firstSheet = sample.sheets[0];
  if (!firstSheet) return;
  const sheetData = firstSheet.rows.map((r) =>
    r.map((c) => (c.raw !== null ? c.raw : c.formatted))
  );
  const ws = XLSX.utils.aoa_to_sheet(sheetData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Posicoes_Transitorias');
  XLSX.writeFile(wb, 'modelo_posicoes_transitorias_C_L_S.xlsx');
}

export function createUpdatedSampleWorkbook(): ParsedWorkbookData {
  const base = createSampleWorkbook();
  const firstSheet = base.sheets[0];
  if (!firstSheet) return base;
  const updatedRows = firstSheet.rows.map((row, rIdx) => {
    if (rIdx === 0) return row;
    const pos = String(row[2]?.raw || '');
    const qty = Number(row[11]?.raw || 0);
    const dateStr = String(row[18]?.raw || '');

    // Simulate partial clearance of older dates in updated extraction
    let nextQty = qty;
    if (dateStr === '19/11/2026') {
      nextQty = pos.startsWith('SUBIDA') ? Math.max(0, Math.round(qty * 0.72)) : Math.max(0, Math.round(qty * 0.8));
    } else if (dateStr === '20/11/2026') {
      nextQty = Math.max(0, Math.round(qty * 0.85));
    } else if (dateStr === '21/11/2026') {
      nextQty = pos.startsWith('RUA') ? Math.max(0, Math.round(qty * 0.9)) : qty;
    } else if (dateStr === '23/11/2026') {
      nextQty = pos.startsWith('PICSHORT') ? qty + 18 : qty;
    }

    const cloned = row.map((c) => ({ ...c }));
    cloned[11] = { raw: nextQty, formatted: String(nextQty), type: 'n' };
    return cloned;
  });

  return {
    ...base,
    fileName: 'exemplo_posicoes_atualizado_hoje.xlsx',
    loadedAt: new Date().toISOString(),
    sheets: [
      {
        ...firstSheet,
        rows: updatedRows,
      },
    ],
  };
}

export function createSampleSorterWorkbook(): ParsedWorkbookData {
  const headers = Array.from({ length: 15 }, () => '');
  headers[2] = 'SETOR';
  headers[3] = 'ESTILO';
  headers[4] = 'PREÇO UNITÁRIO';
  headers[5] = 'COLUNA_F';
  headers[6] = 'COLUNA_G';
  headers[7] = 'SORTER';
  headers[9] = 'DATA_PRAZO';

  const rows: ParsedCell[][] = [headers.map((h) => makeCell(h))];

  const sampleSorterRows: [string, string, number, number, number, string, string][] = [
    ['ELETRONICOS', 'ESTILO-A', 150.0, 320, 290, 'SORTER01', '24/11/2026 10:00'],
    ['VESTUARIO', 'ESTILO-B', 89.9, 450, 410, 'SORTER02', '20/11/2026 14:00'],
    ['CALCADOS', 'ESTILO-C', 199.9, 210, 185, 'SORTER03', '15/11/2026 08:30'],
    ['CASA_DECOR', 'ESTILO-D', 120.0, 310, 300, 'SORTER01', '23/11/2026 16:20'],
    ['BRINQUEDOS', 'ESTILO-E', 79.9, 540, 480, 'SORTER02', '10/11/2026 09:15'],
    ['ESPORTES', 'ESTILO-F', 249.9, 180, 150, 'SORTER03', '18/11/2026 11:45'],
  ];

  sampleSorterRows.forEach(([setor, estilo, preco, fVal, gVal, sorterName, dateStr]) => {
    const row = Array.from({ length: 15 }, () => makeCell(''));
    row[2] = makeCell(setor);
    row[3] = makeCell(estilo);
    row[4] = makeCell(preco);
    row[5] = makeCell(fVal);
    row[6] = makeCell(gVal);
    row[7] = makeCell(sorterName);
    row[9] = makeCell(dateStr);
    rows.push(row);
  });

  return {
    fileName: 'exemplo_painel_sorter.xlsx',
    fileSize: 16384,
    extension: 'xlsx',
    loadedAt: new Date().toISOString(),
    sheets: [
      {
        name: 'Sorter_FGH',
        rowCount: rows.length,
        colCount: 15,
        rows,
        hasDetectedHeader: true,
      },
    ],
  };
}


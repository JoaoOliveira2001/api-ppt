const express = require('express');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: '25mb' }));

const getCellValue = (sheet, address) => {
  const cell = sheet[address];
  if (!cell) {
    return null;
  }
  if (cell.v !== undefined) {
    return cell.v;
  }
  if (cell.w !== undefined) {
    return cell.w;
  }
  return null;
};

const toNumber = (value) => {
  if (value === null || value === undefined) {
    return null;
  }
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }
  if (typeof value === 'string') {
    const sanitized = value
      .trim()
      .replace(/\s+/g, '')
      .replace(/\./g, '')
      .replace(',', '.');
    if (!sanitized || Number.isNaN(Number(sanitized))) {
      return null;
    }
    return Number(sanitized);
  }
  return null;
};

const toStringValue = (value) => {
  if (value === null || value === undefined) {
    return null;
  }
  return String(value).trim();
};

const normalizeIntegerValue = (value) => {
  if (typeof value !== 'number' || Number.isNaN(value)) {
    return null;
  }
  return Math.round(value);
};

const normalizeDecimal = (value, decimals = 2) => {
  if (typeof value !== 'number' || Number.isNaN(value)) {
    return null;
  }
  const factor = 10 ** decimals;
  return Math.round(value * factor) / factor;
};

const parsePercentageCell = (sheet, address) => {
  const cell = sheet[address];
  if (!cell) {
    return null;
  }

  const formatted = typeof cell.w === 'string' ? cell.w : null;
  const hasPercentFormatting =
    (formatted && formatted.includes('%')) ||
    (typeof cell.z === 'string' && cell.z.includes('%'));

  if (typeof cell.v === 'number') {
    if (!Number.isFinite(cell.v)) {
      return null;
    }
    return hasPercentFormatting ? cell.v * 100 : cell.v;
  }

  if (formatted) {
    const formattedNumber = formatted.replace('%', '').replace(/\s+/g, '').replace(',', '.');
    const parsed = Number(formattedNumber);
    if (!Number.isNaN(parsed)) {
      return parsed;
    }
  }

  const raw = getCellValue(sheet, address);
  const numeric = toNumber(raw);
  if (numeric === null) {
    return null;
  }
  return hasPercentFormatting ? numeric * 100 : numeric;
};

const parseConsumoMensal = (sheet) => {
  const rows = [];
  for (let index = 0; index < 12; index += 1) {
    const row = 2 + index;
    const mesValue = getCellValue(sheet, `A${row}`);
    const mesNumero = toNumber(mesValue);
    const ponta = toNumber(getCellValue(sheet, `B${row}`));
    const foraPonta = toNumber(getCellValue(sheet, `C${row}`));
    const reservado = toNumber(getCellValue(sheet, `D${row}`));

    if (mesValue === null && ponta === null && foraPonta === null && reservado === null) {
      continue;
    }

    const item = {
      mes: mesNumero !== null ? mesNumero : toStringValue(mesValue) ?? index + 1,
      ponta_kWh: ponta,
      fora_ponta_kWh: foraPonta,
    };

    if (reservado !== null) {
      item.consumo_reservado_kWh = reservado;
    }

    rows.push(item);
  }
  return rows;
};

const buildCabecalhoFatura = (sheet) => ({
  distribuidora: toStringValue(getCellValue(sheet, 'F3')),
  unidade: toNumber(getCellValue(sheet, 'F2')),
  consumo_medio_kWh_mes: toNumber(getCellValue(sheet, 'F9')),
  modalidade: toStringValue(getCellValue(sheet, 'F6')),
  subgrupo: toStringValue(getCellValue(sheet, 'F5')),
  demanda_contratada: toNumber(getCellValue(sheet, 'F8')),
  observacao: toStringValue(getCellValue(sheet, 'F11')),
  observacoes: null,
});

const buildBandeiras = (sheet) => {
  const getValor = (column, row) => toNumber(getCellValue(sheet, `${column}${row}`));
  const normalizePotencial = (value) => {
    if (typeof value !== 'number' || Number.isNaN(value)) {
      return null;
    }
    return Math.round(value);
  };
  const formatPercentOutput = (value) => {
    if (typeof value !== 'number' || Number.isNaN(value)) {
      return null;
    }
    const normalized = Math.round(value);
    return `${normalized}%`;
  };
  const verde = {
    percentual: parsePercentageCell(sheet, 'Y3'),
    potencial10Anos: getValor('Y', 4),
  };
  const amarela = {
    percentual: parsePercentageCell(sheet, 'Z3'),
    potencial10Anos: getValor('Z', 4),
  };
  const vermelha1 = {
    percentual: parsePercentageCell(sheet, 'AA3'),
    potencial10Anos: getValor('AA', 4),
  };
  const vermelha2 = {
    percentual: parsePercentageCell(sheet, 'AB3'),
    potencial10Anos: getValor('AB', 4),
  };
  const escassez = {
    percentual: parsePercentageCell(sheet, 'AC3'),
    potencial10Anos: getValor('AC', 4),
  };

  return {
    potencial_10_anos_brl: {
      verde: normalizePotencial(verde.potencial10Anos),
      amarela: normalizePotencial(amarela.potencial10Anos),
      vermelha_1: normalizePotencial(vermelha1.potencial10Anos),
      vermelha_2: normalizePotencial(vermelha2.potencial10Anos),
      escassez_hidrica: normalizePotencial(escassez.potencial10Anos),
    },
    economia_percentual: {
      verde: formatPercentOutput(verde.percentual),
      amarela: formatPercentOutput(amarela.percentual),
      vermelha_1: formatPercentOutput(vermelha1.percentual),
      vermelha_2: formatPercentOutput(vermelha2.percentual),
      escassez_hidrica: formatPercentOutput(escassez.percentual),
    },
  };
};

const buildMeioAmbiente = (sheet) => ({
  mensagem: null,
  arvores: normalizeIntegerValue(toNumber(getCellValue(sheet, 'AI3'))),
  campos: normalizeDecimal(toNumber(getCellValue(sheet, 'AI4')), 2),
  toneladas_carbono: normalizeIntegerValue(toNumber(getCellValue(sheet, 'AI5'))),
  poluicao: null,
});

app.get('/', (_, res) => {
  res.json({ status: 'ok', message: 'API PPT pronta' });
});

app.post('/extract-ppt', (req, res) => {
  const { arquivoBase64 } = req.body;

  if (!arquivoBase64 || typeof arquivoBase64 !== 'string') {
    return res.status(400).json({ error: 'Campo arquivoBase64 e obrigatorio.' });
  }

  try {
    const excelBuffer = Buffer.from(arquivoBase64, 'base64');
    const workbook = XLSX.read(excelBuffer, { type: 'buffer' });

    const sheetName = workbook.SheetNames.find(
      (name) => typeof name === 'string' && name.toLowerCase() === 'ppt'
    );

    if (!sheetName) {
      return res.status(404).json({ error: 'A planilha nao contem uma aba chamada "ppt".' });
    }

    const sheet = workbook.Sheets[sheetName];

    // Buscar o nome na aba "Calc Proposta", célula B3
    const calcPropostaSheetName = workbook.SheetNames.find(
      (name) => typeof name === 'string' && name.toLowerCase() === 'calc proposta'
    );
    let nome = null;
    if (calcPropostaSheetName) {
      const calcPropostaSheet = workbook.Sheets[calcPropostaSheetName];
      nome = toStringValue(getCellValue(calcPropostaSheet, 'B3'));
    }

    const cabecalhoFatura = buildCabecalhoFatura(sheet);
    const consumoMensal = parseConsumoMensal(sheet);
    const bandeiras = buildBandeiras(sheet);
    const meioAmbiente = buildMeioAmbiente(sheet);

    const response = {
      pages: [
        {
          pageId: 'P1',
          nome,
        },
        {
          pageId: 'P4',
          titulo: 'ENTENDENDO SUA FATURA',
          cabecalho_fatura: cabecalhoFatura,
          consumo_mensal: consumoMensal,
        },
        {
          pageId: 'P5',
          titulo: 'DIAGNOSTICO',
          itens: [],
          proposta: {
            titulo: null,
            valor_total: null,
            total: null,
          },
        },
        {
          pageId: 'P6',
          titulo: 'ANALISE ECONOMICA - BANDEIRA TARIFARIA',
          potencial_10_anos_brl: bandeiras.potencial_10_anos_brl,
          economia_percentual: bandeiras.economia_percentual,
          percentual_geral: null,
        },
        {
          pageId: 'P7',
          titulo: 'O MELHOR PRECO PRA VOCE',
          economia: {
            mes_brl: null,
            ano_brl: null,
          },
          nota: null,
          proposito_resumo: null,
        },
        {
          pageId: 'P8',
          titulo: 'NOSSO PROPOSITO',
          mensagem: meioAmbiente.mensagem,
          arvores: meioAmbiente.arvores,
          campos: meioAmbiente.campos,
          toneladas_carbono: meioAmbiente.toneladas_carbono,
          poluicao: meioAmbiente.poluicao,
        },
      ],
    };

    return res.json(response);
  } catch (error) {
    console.error('Erro ao processar arquivo:', error);
    return res.status(400).json({ error: 'Nao foi possivel processar o arquivo fornecido.' });
  }
});

app.listen(PORT, () => {
  console.log(`Servidor iniciado na porta ${PORT}`);
});

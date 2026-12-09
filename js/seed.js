/* AMBIENTE DE TESTE · dados 100% fictícios (TESTE-IA) */
window.SEED_TESTE=function(){
// Dados FICTÍCIOS do ambiente de teste (nada real: nomes "TESTEIA", placas TST, NFs TESTE-IA).
const D = 86400000;
const dmy = d => String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth() + 1).padStart(2, '0') + '/' + d.getFullYear();
const dia = n => dmy(new Date(Date.now() - n * D));

// GERENCIAMENTO DE RISCO: título na linha 1, cabeçalho na linha 2 (mesmo formato da planilha real)
const CAB_GR = ['*', 'PROPRIETÁRIO', 'CPF / CNPJ PROPRIETARIO', 'TEL. PROPRIETÁRIO', 'OPERAÇÃO', 'PERFIL DE AGREGADO', 'STATUS', 'MOTORISTA', 'CPF / CNPJ MOTORISTA', 'TELEFONE', 'ORIGEM', 'PLACA 1', 'PLACA 2', 'PERFIL VEICULO'];
const m = (op, st, mot, p1, p2, pf) => ['', '', '', '', op, '', st, mot, '', '', '', p1, p2 || '', pf];
const motoristas = [
  CAB_GR.map(() => '').map((x, i) => i === 0 ? 'TESTE-IA · GERENCIAMENTO DE RISCO (dados fictícios)' : ''),
  CAB_GR,
  m('CAFÉ 3C - GLP', 'ATIVO', 'MOTORISTA ALFA TESTEIA', 'TST1A01', '', 'VUC'),
  m('CAFÉ 3C - GLP', 'ATIVO', 'MOTORISTA BRAVO TESTEIA', 'TST1A02', '', 'VUC'),
  m('CAFÉ 3C - GLP', 'ATIVO', 'MOTORISTA CHARLIE TESTEIA', 'TST1A03', '', 'TOCO'),
  m('CAFÉ 3C - GLP', 'ATIVO', 'MOTORISTA DELTA TESTEIA', 'TST1A04', '', 'TRUCK'),
  m('CAFÉ 3C - GLP', 'ATIVO', 'MOTORISTA ECHO TESTEIA', 'TST1A05', '', 'VUC'),
  m('CAFÉ 3C - GLP', 'INATIVO', 'MOTORISTA FOXTROT TESTEIA', 'TST1A06', '', 'VUC'),
  m('CAFÉ 3C - SUMARE', 'ATIVO', 'MOTORISTA GOLF TESTEIA', 'TST2B01', '', 'TRUCK'),
  m('CAFÉ 3C - SUMARE', 'ATIVO', 'MOTORISTA HOTEL TESTEIA', 'TST2B02', '', 'HR'),
  m('CAFÉ 3C - SUMARE', 'ATIVO', 'MOTORISTA INDIA TESTEIA', 'TST2B03', '', 'TOCO'),
  m('ARCOR', 'ATIVO', 'MOTORISTA JULIET TESTEIA', 'TST3C01', 'TST3C11', 'CARRETA'),
  m('ARCOR', 'ATIVO', 'MOTORISTA KILO TESTEIA', 'TST3C02', 'TST3C12', 'CARRETA'),
  m('ARCOR', 'ATIVO', 'MOTORISTA LIMA TESTEIA', 'TST3C03', '', 'TRUCK'),
  m('ARCOR', 'ATIVO', 'MOTORISTA MIKE TESTEIA', 'TST3C04', 'TST3C14', 'CARRETA'),
  m('FLORA', 'ATIVO', 'MOTORISTA NOVEMBER TESTEIA', 'TST4D01', '', 'TRUCK'),
  m('FLORA', 'ATIVO', 'MOTORISTA OSCAR TESTEIA', 'TST4D02', '', 'TOCO'),
  m('FLORA', 'ATIVO', 'MOTORISTA PAPA TESTEIA', 'TST4D03', '', 'CARRETA'),
  m('SUPPLEY', 'ATIVO', 'MOTORISTA QUEBEC TESTEIA', 'TST5E01', '', 'VUC'),
  m('SUPPLEY', 'ATIVO', 'MOTORISTA ROMEO TESTEIA', 'TST5E02', '', 'HR'),
  m('NADIR', 'ATIVO', 'MOTORISTA SIERRA TESTEIA', 'TST6F01', 'TST6F11', 'CARRETA'),
  m('NADIR', 'ATIVO', 'MOTORISTA TANGO TESTEIA', 'TST6F02', '', 'TRUCK'),
  m('WINNER/BANGTOYS', 'ATIVO', 'MOTORISTA UNIFORM TESTEIA', 'TST7G01', '', 'VUC'),
  m('WINNER/BANGTOYS', 'ATIVO', 'MOTORISTA VICTOR TESTEIA', 'TST7G02', '', 'VUC'),
];

const sacResp = [
  ['SAC TESTE', 'SAC DOIS TESTE'],
  ['MOTORISTA ALFA TESTEIA', 'MOTORISTA GOLF TESTEIA'],
  ['MOTORISTA BRAVO TESTEIA', 'MOTORISTA JULIET TESTEIA'],
  ['MOTORISTA CHARLIE TESTEIA', 'MOTORISTA NOVEMBER TESTEIA'],
  ['MOTORISTA DELTA TESTEIA', 'MOTORISTA QUEBEC TESTEIA'],
  ['MOTORISTA ECHO TESTEIA', 'MOTORISTA SIERRA TESTEIA'],
];

// Abas de clientes (cabeçalhos iguais aos reais, dados fictícios)
const CAB_CAFE = ['EMITIDO ','MANIFESTO','OBSERVAÇÃO','DATA SAÍDA','CARREGAMENTO','CARREGAMENTO','STATUS','SENHAS','Cod cliente','PLANO ','CLIENTE','NF','PESO','CIDADE','MOTORISTA','PLACA','PERFIL COBRANÇA','PERFIL PAGAMENTO','TIPO DE PAGAMENTO','STATUS SAC','GREENMILE',' PAGAMENTO','STATUS NOTA','CANHOTO'];
const lc = (n, plano, cli, nf, cid, mot, placa, st) => { const r = Array(CAB_CAFE.length).fill('');
  Object.assign(r, { 0: 'EMITIDO', 1: 'TESTE-IA', 3: dia(n), 4: 'GLP', 9: plano, 10: cli, 11: nf, 13: cid, 14: mot, 15: placa, 19: st }); return r; };
const ST_SAC = ['ENTREGUE ', 'FALTA DE TEMPO HABIL', 'REENTREGA', 'DEVOLUÇÃO', 'EM ROTA', 'FINALIZADO'];
const cafe = [CAB_CAFE,
  lc(0, 'TESTE-IA-P101', 'MERCADO TESTE-IA 1', 'TESTE-IA-0001', 'GUARULHOS', 'MOTORISTA ALFA TESTEIA', 'TST1A01', ''),
  lc(0, 'TESTE-IA-P101', 'MERCADO TESTE-IA 2', 'TESTE-IA-0002', 'GUARULHOS', 'MOTORISTA ALFA TESTEIA', 'TST1A01', 'EM ROTA'),
  lc(1, 'TESTE-IA-P102', 'MERCADO TESTE-IA 3', 'TESTE-IA-0003', 'SÃO PAULO', 'MOTORISTA BRAVO TESTEIA', 'TST1A02', 'FALTA DE TEMPO HABIL'),
  lc(1, 'TESTE-IA-P102', 'MERCADO TESTE-IA 4', 'TESTE-IA-0004', 'SÃO PAULO', 'MOTORISTA BRAVO TESTEIA', 'TST1A02', 'ENTREGUE '),
  lc(0, 'TESTE-IA-P103', 'MERCADO TESTE-IA 5', 'TESTE-IA-0005', 'ARUJÁ', 'MOTORISTA CHARLIE TESTEIA', 'TST1A03', 'REENTREGA'),
  lc(2, 'TESTE-IA-P104', 'MERCADO TESTE-IA 6', 'TESTE-IA-0006', 'ARUJÁ', 'MOTORISTA DELTA TESTEIA', 'TST1A04', ''),
  lc(0, 'TESTE-IA-P105', 'MERCADO TESTE-IA 7', 'TESTE-IA-0007', 'GUARULHOS', 'MOTORISTA ECHO TESTEIA', 'TST1A05', ''),
  lc(0, 'TESTE-IA-P106', 'MERCADO TESTE-IA 8', 'TESTE-IA-0008', 'SUZANO', 'MOTORISTA GOLF TESTEIA', 'TST2B01', ''),
];
const CAB_SJC = CAB_CAFE.map((h, i) => i === 22 ? 'STATUS SAC' : h);
const sjc = [CAB_SJC,
  lc(0, 'TESTE-IA-S201', 'LOJA TESTE-IA SJC 1', 'TESTE-IA-J001', 'SÃO JOSÉ DOS CAMPOS', 'MOTORISTA DELTA TESTEIA', 'TST1A04', ''),
  lc(1, 'TESTE-IA-S202', 'LOJA TESTE-IA SJC 2', 'TESTE-IA-J002', 'TAUBATÉ', 'MOTORISTA ECHO TESTEIA', 'TST1A05', 'REENTREGA'),
  lc(0, 'TESTE-IA-S203', 'LOJA TESTE-IA SJC 3', 'TESTE-IA-J003', 'CUNHA', 'MOTORISTA GOLF TESTEIA', 'TST2B01', ''),
];
const CAB_ITA = CAB_CAFE.slice();
const ita = [CAB_ITA,
  lc(0, 'TESTE-IA-I301', 'LOJA TESTE-IA ITA 1', 'TESTE-IA-I001', 'ITAQUAQUECETUBA', 'MOTORISTA CHARLIE TESTEIA', 'TST1A03', ''),
];
const CAB_SUM = CAB_CAFE.map((h, i) => i === 22 ? 'STATUS NOTA' : h);
const lsum = (n, plano, cli, nf, cid, mot, placa, st) => { const r = lc(n, plano, cli, nf, cid, mot, placa, ''); r[22] = st; return r; };
const sumare = [CAB_SUM,
  lsum(0, 'TESTE-IA-U401', 'CLIENTE TESTE-IA SUMARÉ 1', 'TESTE-IA-U001', 'SUMARÉ', 'MOTORISTA GOLF TESTEIA', 'TST2B01', ''),
  lsum(1, 'TESTE-IA-U402', 'CLIENTE TESTE-IA SUMARÉ 2', 'TESTE-IA-U002', 'CAMPINAS', 'MOTORISTA ALFA TESTEIA', 'TST1A01', 'EM ROTA'),
];
const agudos = [CAB_SUM,
  lsum(0, 'TESTE-IA-G501', 'CLIENTE TESTE-IA AGUDOS 1', 'TESTE-IA-G001', 'AGUDOS', 'MOTORISTA BRAVO TESTEIA', 'TST1A02', ''),
];

const CAB_ARC = ['DATA','STATUS EMISSÃO','NÚMERO EMISSÃO CTE/MIN.','STATUS MANIFESTO','MANIFESTO','CARREGADO?','STATUS ENTREGA','CANHOTO','PAGAMENTO','TIPO DE OPERAÇÃO','ORIGEM','DESTINO','TIPO VEICULO','OC','NOTA FISCAL','NOTA PBR','TIPO DE FRETE','VALOR FRETE','MOTORISTA','PLACA'];
const larc = (n, man, st, nf, dest, mot, placa) => [dia(n), 'EMITIDO', '-', 'EMITIDO', man, 'TRUE', st, 'SIM', 'LIBERADO', 'TRANSFERÊNCIA', 'CAMPINAS', dest, 'CARRETA', 'TESTE-IA', nf, '', 'DEDICADO', '', mot, placa];
const ST_ENT = ['EM ROTA', 'FINALIZADO', 'ENTREGUE', 'REENTREGA', 'DEVOLUÇÃO'];
const arcor = [CAB_ARC,
  larc(0, 'TESTE-IA-M601', '', 'TESTE-IA-A001', 'EXTREMA', 'MOTORISTA JULIET TESTEIA', 'TST3C01'),
  larc(1, 'TESTE-IA-M602', 'EM ROTA', 'TESTE-IA-A002', 'EXTREMA', 'MOTORISTA JULIET TESTEIA', 'TST3C01'),
  larc(0, 'TESTE-IA-M603', 'FINALIZADO', 'TESTE-IA-A003', 'EXTREMA', 'MOTORISTA ALFA TESTEIA', 'TST1A01'),
  larc(0, 'TESTE-IA-M604', '', 'TESTE-IA-A004', 'BRAGANÇA PAULISTA', 'MOTORISTA ALFA TESTEIA', 'TST1A01'),
  larc(2, 'TESTE-IA-M605', 'REENTREGA', 'TESTE-IA-A005', 'EXTREMA', 'MOTORISTA BRAVO TESTEIA', 'TST1A02'),
];
const CAB_GEN = ['DATA','PLANO','NOTA FISCAL','CLIENTE','CIDADE','MOTORISTA','PLACA','STATUS ENTREGA'];
const lg = (n, plano, nf, cli, cid, mot, placa, st) => [dia(n), plano, nf, cli, cid, mot, placa, st];
const suppley = [CAB_GEN,
  lg(0, 'TESTE-IA-Y701', 'TESTE-IA-Y001', 'CLIENTE TESTE-IA SUPPLEY 1', 'BARUERI', 'MOTORISTA QUEBEC TESTEIA', 'TST5E01', ''),
  lg(1, 'TESTE-IA-Y702', 'TESTE-IA-Y002', 'CLIENTE TESTE-IA SUPPLEY 2', 'OSASCO', 'MOTORISTA ECHO TESTEIA', 'TST1A05', 'EM ROTA'),
];
const flora = [CAB_GEN,
  lg(0, 'TESTE-IA-F801', 'TESTE-IA-F001', 'CLIENTE TESTE-IA FLORA 1', 'JUNDIAÍ', 'MOTORISTA NOVEMBER TESTEIA', 'TST4D01', ''),
  lg(0, 'TESTE-IA-F802', 'TESTE-IA-F002', 'CLIENTE TESTE-IA FLORA 2', 'LOUVEIRA', 'MOTORISTA NOVEMBER TESTEIA', 'TST4D01', 'REENTREGA'),
  lg(1, 'TESTE-IA-F803', 'TESTE-IA-F003', 'CLIENTE TESTE-IA FLORA 3', 'ITUPEVA', 'MOTORISTA CHARLIE TESTEIA', 'TST1A03', ''),
];
const floraBauru = [CAB_GEN, lg(0, 'TESTE-IA-B901', 'TESTE-IA-B001', 'CLIENTE TESTE-IA FLORA BAURU', 'BAURU', 'MOTORISTA NOVEMBER TESTEIA', 'TST4D01', '')];
const nadir = [CAB_GEN,
  lg(0, 'TESTE-IA-N101', 'TESTE-IA-N001', 'CLIENTE TESTE-IA NADIR 1', 'SUZANO', 'MOTORISTA SIERRA TESTEIA', 'TST6F01', ''),
  lg(3, 'TESTE-IA-N102', 'TESTE-IA-N002', 'CLIENTE TESTE-IA NADIR 2', 'MOGI DAS CRUZES', 'MOTORISTA DELTA TESTEIA', 'TST1A04', 'EM ROTA'),
];
const winD = [CAB_GEN, lg(0, 'TESTE-IA-W101', 'TESTE-IA-W001', 'CLIENTE TESTE-IA WINNER 1', 'GUARULHOS', 'MOTORISTA UNIFORM TESTEIA', 'TST7G01', '')];
const winA = [CAB_GEN, lg(1, 'TESTE-IA-W201', 'TESTE-IA-W002', 'CLIENTE TESTE-IA WINNER 2', 'GUARULHOS', 'MOTORISTA VICTOR TESTEIA', 'TST7G02', 'EM ROTA')];

const fonteTabs = { 'SAC RESPONSAVEL': sacResp, 'GERENCIAMENTO DE RISCO': motoristas, 'CAFÉ-GRU': cafe, 'CAFÉ - SJC': sjc, 'CAFÉ-ITA': ita,
  'CAFÉ - SUMARÉ': sumare, 'CAFÉ-AGUDOS (BAURU)': agudos, 'ARCOR': arcor, 'SUPPLEY': suppley, 'FLORA BASE': flora, 'FLORA BAURU': floraBauru,
  'NADIR DISTRIBUIÇÃO': nadir, 'WINNER/BANGTOYS DISTRIBUIÇÃO': winD, 'WINNER/BANGTOYS ARMAZENAGEM': winA };
// validação (lista de status) por aba: [nome da aba, cabeçalho da coluna de status]
const validacoes = [['CAFÉ-GRU', 'STATUS SAC', ST_SAC], ['CAFÉ - SJC', 'STATUS SAC', ST_SAC], ['CAFÉ-ITA', 'STATUS SAC', ST_SAC],
  ['CAFÉ - SUMARÉ', 'STATUS NOTA', ST_SAC], ['CAFÉ-AGUDOS (BAURU)', 'STATUS NOTA', ST_SAC], ['ARCOR', 'STATUS ENTREGA', ST_ENT], ['SUPPLEY', 'STATUS ENTREGA', ST_ENT],
  ['FLORA BASE', 'STATUS ENTREGA', ST_ENT], ['FLORA BAURU', 'STATUS ENTREGA', ST_ENT], ['NADIR DISTRIBUIÇÃO', 'STATUS ENTREGA', ST_ENT],
  ['WINNER/BANGTOYS DISTRIBUIÇÃO', 'STATUS ENTREGA', ST_ENT], ['WINNER/BANGTOYS ARMAZENAGEM', 'STATUS ENTREGA', ST_ENT]];

const PESSOAS_TESTE = [
  { id: 'P-TESTE-SAC', nome: 'SAC TESTE', email: 'sac.teste@teste', area: 'SAC', pin: '1111', ops: '' },
  { id: 'P-TESTE-PROG', nome: 'PROGRAMAÇÃO TESTE', email: 'prog.teste@teste', area: 'OPERAÇÃO / PROGRAMAÇÃO', pin: '2222', ops: 'CAFÉ 3C - GLP' },
  { id: 'P-TESTE-OPE', nome: 'OPERAÇÃO TESTE', email: 'op.teste@teste', area: 'OPERAÇÃO / PROGRAMAÇÃO', pin: '3333', ops: 'ARCOR | FLORA' },
  { id: 'P-TESTE-GES', nome: 'GESTÃO TESTE', email: 'gestao.teste@teste', area: 'GESTÃO', pin: '4444', ops: '' },
  { id: 'P-TESTE-SAC2', nome: 'SAC DOIS TESTE', email: 'sac2.teste@teste', area: 'SAC', pin: '5555', ops: '' },
  { id: 'P-TESTE-PROG2', nome: 'PROGRAMAÇÃO DOIS TESTE', email: 'prog2.teste@teste', area: 'OPERAÇÃO / PROGRAMAÇÃO', pin: '6666', ops: 'NADIR | SUPPLEY' },
  { id: 'P-TESTE-EMI', nome: 'EMISSÃO TESTE', email: 'emissao.teste@teste', area: 'EMISSÃO', pin: '7777', ops: 'CAFÉ 3C - SUMARE' },
  { id: 'P-TESTE-GR', nome: 'GR TESTE', email: 'gr.teste@teste', area: 'GR', pin: '8888', ops: 'FLORA' },
  { id: 'P-TESTE-CON', nome: 'CONTRATAÇÃO TESTE', email: 'contratacao.teste@teste', area: 'CONTRATAÇÃO', pin: '9999', ops: '' },
];
const cabP = ['ID','NOME','EMAIL','AREA','ATIVO','ATUALIZADO_EM','ATUALIZADO_POR','PIN','PIN_DEFINIDO','OPERACOES'];
const CAB_B = ['ID','DATA_HORA_ENVIO','TURNO','TEMA','DE_EMAIL','DE_NOME','PARA_EMAIL','PARA_NOME','CONTEUDO_JSON','RESUMO','STATUS','DATA_HORA_ACEITE','COMENTARIO_ACEITE','DE_ID','PARA_ID','PARA2_EMAIL','PARA2_NOME','PARA2_ID','STATUS_P1','ACEITE_P1_EM','STATUS_P2','ACEITE_P2_EM','COMENTARIO_P1','COMENTARIO_P2'];
const P = Object.fromEntries(PESSOAS_TESTE.map(p => [p.id, p]));
function cont(o) { return Object.assign({ data_prog: '', total_planos: '', planos_programados: '', carregados: '', pend_carreg: '', impactados: [], cancelados: [], sac: [], reentregas: [], pendencias: { itens: [], outra: '' }, obs: '',
  setor: '', ops: [], cont: { total: '', indisp: '', ofert: '', prog: '', carreg: '', aguard: '' }, contMan: {}, sac_status: [] }, o); }
function hist(id, horasAtras, turno, de, para, c, resumo, status, coment) {
  const env = new Date(Date.now() - horasAtras * 3600000), d = P[de], pa = P[para];
  const ace = status === 'PENDENTE' ? '' : new Date(env.getTime() + 1800000);
  return [id, env, turno, 'PASSAGEM DE TURNO', d.email, d.nome, pa.email, pa.nome, JSON.stringify(c), resumo, status, ace, coment || '', d.id, pa.id, '', '', '', status === 'PENDENTE' ? '' : status, ace, '', '', coment || '', ''];
}
const historico = [
  hist('PB-TESTE-IA-0001', 60, 'Noite', 'P-TESTE-PROG', 'P-TESTE-OPE', cont({ setor: 'PROGRAMAÇÃO', ops: ['CAFÉ 3C - GLP'],
    cont: { total: '5', indisp: '1', ofert: '1', prog: '2', carreg: '1', aguard: '1' },
    veiculos: { ops: ['CAFÉ 3C - GLP'], cont: { total: '5', indisp: '1', ofert: '1', prog: '2', carreg: '1', aguard: '1' }, manual: [], fonte: 'GERENCIAMENTO DE RISCO', lista: [
      { id: 'TST1A01', placa: 'TST1A01', placa2: '', motorista: 'MOTORISTA ALFA TESTEIA', perfil: 'VUC', operacao: 'CAFÉ 3C - GLP', status: 'Carregado', k: 'carreg' },
      { id: 'TST1A02', placa: 'TST1A02', placa2: '', motorista: 'MOTORISTA BRAVO TESTEIA', perfil: 'VUC', operacao: 'CAFÉ 3C - GLP', status: 'Programado', k: 'prog' },
      { id: 'TST1A03', placa: 'TST1A03', placa2: '', motorista: 'MOTORISTA CHARLIE TESTEIA', perfil: 'TOCO', operacao: 'CAFÉ 3C - GLP', status: 'Indisponível', k: 'indisp' },
      { id: 'TST1A04', placa: 'TST1A04', placa2: '', motorista: 'MOTORISTA DELTA TESTEIA', perfil: 'TRUCK', operacao: 'CAFÉ 3C - GLP', status: 'Aguardando carregamento', k: 'aguard' },
      { id: 'TST1A05', placa: 'TST1A05', placa2: '', motorista: 'MOTORISTA ECHO TESTEIA', perfil: 'VUC', operacao: 'CAFÉ 3C - GLP', status: 'Ofertado para o cliente', k: 'ofert' }] },
    total_planos: '12', planos_programados: '10', carregados: '8', pend_carreg: '2',
    impactados: [{ plano: 'TESTE-IA-P101', motivo: 'Atraso na liberação (fictício)' }],
    cancelados: [{ plano: 'TESTE-IA-A004', cliente: 'ARCOR', motivo: 'Cliente pediu reagendamento (fictício)' }],
    reentregas: [{ data: dia(2), cliente: 'FLORA', motorista_plano: 'MOTORISTA NOVEMBER TESTEIA — TESTE-IA-F802', situacao: 'Reagendada para amanhã' }],
    pendencias: { itens: ['Confirmar carregamento do TST1A04'], outra: '' }, obs: 'Passagem fictícia de teste (Programação).' }),
    'TESTE-IA · Programação noite', 'ACEITO', 'Recebido, obrigado (teste).'),
  hist('PB-TESTE-IA-0002', 36, 'Dia', 'P-TESTE-SAC', 'P-TESTE-GES', cont({ setor: 'SAC',
    sac_status: [{ aba: 'CAFÉ-GRU', cli: 'CAFÉ 3C · GRU', linha: 2, nf: 'TESTE-IA-0001', plano: 'TESTE-IA-P101', cliente: 'MERCADO TESTE-IA 1', motorista: 'MOTORISTA ALFA TESTEIA', antes: '', status: 'ENTREGUE ', em: dia(1) + ' 18:20' }],
    sac: [{ plano: 'TESTE-IA-P103', placa: 'TST1A03', situacao: 'Reentrega pendente' }],
    impactados: [], cancelados: [{ plano: 'TESTE-IA-Y701', cliente: 'SUPPLEY', motivo: 'Sem janela de recebimento (fictício)' }],
    reentregas: [{ data: dia(1), cliente: 'CAFÉ 3C', motorista_plano: 'MOTORISTA CHARLIE TESTEIA — TESTE-IA-P103', situacao: 'Aguardando nova data' }],
    pendencias: { itens: ['Retornar ao cliente TESTE-IA sobre NF TESTE-IA-0005'], outra: '' }, obs: 'Passagem fictícia de teste (SAC).' }),
    'TESTE-IA · SAC dia', 'ACEITO COM RESSALVA', 'Verificar a reentrega (teste).'),
  hist('PB-TESTE-IA-0003', 12, 'Noite', 'P-TESTE-OPE', 'P-TESTE-PROG', cont({ setor: 'OPERAÇÃO', ops: ['ARCOR', 'FLORA'],
    cont: { total: '7', indisp: '1', ofert: '2', prog: '3', carreg: '1', aguard: '0' },
    veiculos: { ops: ['ARCOR', 'FLORA'], cont: { total: '7', indisp: '1', ofert: '2', prog: '3', carreg: '1', aguard: '0' }, manual: [], fonte: 'GERENCIAMENTO DE RISCO', lista: [
      { id: 'TST3C01', placa: 'TST3C01', placa2: 'TST3C11', motorista: 'MOTORISTA JULIET TESTEIA', perfil: 'CARRETA', operacao: 'ARCOR', status: 'Programado', k: 'prog' },
      { id: 'TST3C02', placa: 'TST3C02', placa2: 'TST3C12', motorista: 'MOTORISTA KILO TESTEIA', perfil: 'CARRETA', operacao: 'ARCOR', status: 'Ofertado para o cliente', k: 'ofert' },
      { id: 'TST4D01', placa: 'TST4D01', placa2: '', motorista: 'MOTORISTA NOVEMBER TESTEIA', perfil: 'TRUCK', operacao: 'FLORA', status: 'Carregado', k: 'carreg' },
      { id: 'TST4D02', placa: 'TST4D02', placa2: '', motorista: 'MOTORISTA OSCAR TESTEIA', perfil: 'TOCO', operacao: 'FLORA', status: 'Indisponível', k: 'indisp' }] },
    impactados: [{ plano: 'TESTE-IA-F801', motivo: 'Veículo em manutenção (fictício)' }],
    cancelados: [], reentregas: [], pendencias: { itens: ['Enviar comprovante da NF TESTE-IA-A002'], outra: '' }, obs: 'Passagem fictícia de teste (Operação).' }),
    'TESTE-IA · Operação noite', 'PENDENTE', ''),
  hist('PB-TESTE-IA-0004', 3, 'Dia', 'P-TESTE-GES', 'P-TESTE-SAC', cont({ setor: 'GESTÃO',
    impactados: [{ plano: 'TESTE-IA-P102', motivo: 'Mudança de janela (fictício)' }],
    cancelados: [{ plano: 'TESTE-IA-I301', cliente: 'CAFÉ 3C · ITA', motivo: 'Pedido duplicado (fictício)' }],
    reentregas: [{ data: dia(0), cliente: 'NADIR', motorista_plano: 'MOTORISTA SIERRA TESTEIA — TESTE-IA-N101', situacao: 'Cliente remarcou' }],
    pendencias: { itens: ['Revisar indicadores da semana'], outra: '' }, obs: 'Passagem fictícia de teste (Gestão).' }),
    'TESTE-IA · Gestão dia', 'PENDENTE', ''),
];
const appTabs = {
  'USUARIOS': [['E-MAIL', 'NOME', 'PERFIL', 'ATIVO']],
  'PESSOAS_PASSAGEM': [cabP].concat(PESSOAS_TESTE.map(p => [p.id, p.nome, p.email, p.area, p.id === 'P-TESTE-GR' ? 'NÃO' : 'SIM', '', '', '', '', p.ops])), // GR desativado (09/12)
  'PASSAGEM_BASTAO': [CAB_B].concat(historico),
  'PASSAGEM_COMENTARIOS': [['ID_PASSAGEM', 'DATA_HORA', 'EMAIL', 'NOME', 'SECAO', 'TEXTO', 'PESSOA_ID']],
  'VEICULOS': [['PLACA', 'PERFIL', 'CAPACIDADE_PALETES', 'MOTORISTA', 'TIPO', 'STATUS', 'OBSERVACAO', 'ATUALIZADO_POR', 'ATUALIZADO_EM']],
  'CAFÉ-GRU': [CAB_CAFE],
};
return { fonteTabs, validacoes, appTabs, PESSOAS_TESTE };

};
window.SEED_TESTE_PINS=function(api){window.SEED_TESTE().PESSOAS_TESTE.forEach(function(p){api.pinGravar_(p.id,api.hashPin_(p.id,p.pin),'SIM','AMBIENTE DE TESTE');});};

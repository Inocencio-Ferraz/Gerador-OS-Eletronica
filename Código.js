const ID_PLANILHA = "1X0jjZKfoP7WqIWlVQ4mKjq8aFBkOf-Ex-0IzNdMKfF0";

const STATUS_VALIDOS = [
  "Recebido",
  "Em análise",
  "Aguardando aprovação",
  "Aguardando peças",
  "Em manutenção",
  "Concluído",
  "Entregue",
  "Cancelado",
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Eletrônica Soares - Ordens de Serviço")
    .setFaviconUrl("https://img.icons8.com/fluency/48/maintenance.png")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function obterAbas() {
  const planilha = SpreadsheetApp.openById(ID_PLANILHA);
  const clientes = planilha.getSheetByName("Clientes");
  const ordens = planilha.getSheetByName("Ordens_Servico");

  if (!clientes || !ordens) {
    throw new Error("As abas Clientes e Ordens_Servico precisam existir.");
  }

  const cabecalhos = [
    [11, "Valor_Recebido"],
    [12, "Forma_Pagamento"],
    [13, "Data_Pagamento"],
    [14, "Gasto"],
    [15, "Data_Gasto"],
  ];

  cabecalhos.forEach(([coluna, titulo]) => {
    if (!ordens.getRange(1, coluna).getValue()) {
      ordens.getRange(1, coluna).setValue(titulo);
    }
  });

  return { clientes, ordens };
}

/* LEMBRETES */

function obterAbaLembretes() {
  const planilha = SpreadsheetApp.openById(ID_PLANILHA);
  let aba = planilha.getSheetByName("Lembretes");

  if (!aba) {
    aba = planilha.insertSheet("Lembretes");
    aba.getRange("A1:B1").setValues([["Conteudo", "Atualizado_em"]]);
    aba.getRange("A2").setValue("");
  }

  return aba;
}

function obterLembretes() {
  const aba = obterAbaLembretes();
  return String(aba.getRange("A2").getValue() || "");
}

function salvarLembretes(texto) {
  const conteudo = String(texto || "");

  if (conteudo.length > 10000) {
    throw new Error("Os lembretes devem ter no máximo 10.000 caracteres.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const aba = obterAbaLembretes();

    aba.getRange("A2:B2").setValues([[conteudo, new Date()]]);

    return "Lembretes salvos na planilha com sucesso!";
  } finally {
    lock.releaseLock();
  }
}

/* FUNÇÕES AUXILIARES */

function numero(valor) {
  if (typeof valor === "number") return valor;
  return Number(String(valor || "0").replace(",", ".")) || 0;
}

function telefoneNormalizado(valor) {
  return String(valor || "").replace(/\D/g, "");
}

function formatarData(valor) {
  if (!valor) return "";

  const data = valor instanceof Date ? valor : new Date(valor);

  if (isNaN(data.getTime())) return String(valor);

  return Utilities.formatDate(
    data,
    Session.getScriptTimeZone(),
    "dd/MM/yyyy HH:mm",
  );
}

function formatarDataISO(valor) {
  if (!valor) return "";

  const data = valor instanceof Date ? valor : new Date(valor);

  if (isNaN(data.getTime())) return "";

  return Utilities.formatDate(data, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function localizarLinhaOS(aba, numeroOS) {
  const ultima = aba.getLastRow();

  if (ultima < 2) {
    throw new Error("Nenhuma OS cadastrada.");
  }

  const ids = aba.getRange(2, 1, ultima - 1, 1).getValues();

  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(numeroOS)) {
      return i + 2;
    }
  }

  throw new Error("Ordem de Serviço não encontrada.");
}

/* CADASTRO DE ORDEM DE SERVIÇO */

function salvarOS(dados) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const { clientes, ordens } = obterAbas();

    const nome = String(dados.nome || "").trim();
    const telefone = String(dados.telefone || "").trim();
    const marca = String(dados.marca || "").trim();
    const valor = numero(dados.valor);
    const gasto = numero(dados.gasto);
    const status = String(dados.status || "Recebido");

    if (!nome || !telefoneNormalizado(telefone) || !marca) {
      throw new Error("Preencha nome, telefone e marca.");
    }

    if (valor < 0 || !isFinite(valor)) {
      throw new Error("O valor informado é inválido.");
    }

    if (gasto < 0 || !isFinite(gasto)) {
      throw new Error("O gasto informado é inválido.");
    }

    if (!STATUS_VALIDOS.includes(status)) {
      throw new Error("Status inválido.");
    }

    const agora = new Date();
    const telefoneBusca = telefoneNormalizado(telefone);
    let idCliente = "";

    if (clientes.getLastRow() >= 2) {
      const registros = clientes
        .getRange(2, 1, clientes.getLastRow() - 1, 4)
        .getValues();

      for (const linha of registros) {
        if (telefoneNormalizado(linha[2]) === telefoneBusca) {
          idCliente = String(linha[0]);
          break;
        }
      }
    }

    if (!idCliente) {
      idCliente = "CLI" + Utilities.getUuid().slice(0, 8).toUpperCase();
      clientes.appendRow([idCliente, nome, telefone, agora]);
    }

    const numeroOS =
      "OS" +
      Utilities.formatDate(agora, Session.getScriptTimeZone(), "yyyyMMdd") +
      Utilities.getUuid().slice(0, 6).toUpperCase();

    ordens.appendRow([
      numeroOS,
      idCliente,
      agora,
      marca,
      dados.polegadas || "",
      dados.diagnostico || "",
      dados.servico || "",
      valor,
      status,
      dados.observacoes || "",
      0,
      "",
      "",
      gasto,
      gasto > 0 ? agora : "",
    ]);

    return "Ordem de Serviço " + numeroOS + " cadastrada com sucesso!";
  } finally {
    lock.releaseLock();
  }
}

/* LISTAGEM DE ORDENS DE SERVIÇO */

function listarOS() {
  const { clientes, ordens } = obterAbas();
  const mapaClientes = {};

  if (clientes.getLastRow() >= 2) {
    const dadosClientes = clientes
      .getRange(2, 1, clientes.getLastRow() - 1, 4)
      .getValues();

    dadosClientes.forEach((linha) => {
      const id = String(linha[0] || "");

      if (id) {
        mapaClientes[id] = {
          nome: String(linha[1] || ""),
          telefone: String(linha[2] || ""),
        };
      }
    });
  }

  if (ordens.getLastRow() < 2) return [];

  const registros = ordens
    .getRange(2, 1, ordens.getLastRow() - 1, 15)
    .getValues();

  return registros
    .filter((linha) => String(linha[0] || "").startsWith("OS"))
    .map((linha) => {
      const cliente = mapaClientes[String(linha[1])] || {
        nome: "Cliente não localizado",
        telefone: "",
      };

      return {
        numero: String(linha[0]),
        idCliente: String(linha[1]),
        data: formatarData(linha[2]),
        dataISO: formatarDataISO(linha[2]),
        nome: cliente.nome,
        telefone: cliente.telefone,
        marca: String(linha[3] || ""),
        polegadas: String(linha[4] || ""),
        diagnostico: String(linha[5] || ""),
        servico: String(linha[6] || ""),
        valor: numero(linha[7]),
        status: String(linha[8] || "Recebido"),
        observacoes: String(linha[9] || ""),
        recebido: numero(linha[10]),
        formaPagamento: String(linha[11] || ""),
        dataPagamento: formatarData(linha[12]),
        dataPagamentoISO: formatarDataISO(linha[12]),
        gasto: numero(linha[13]),
        dataGastoISO: formatarDataISO(linha[14]) || formatarDataISO(linha[2]),
      };
    })
    .reverse();
}

/* ATUALIZAÇÃO DE STATUS */

function atualizarStatusOS(numeroOS, novoStatus) {
  if (!STATUS_VALIDOS.includes(novoStatus)) {
    throw new Error("Status inválido.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const { ordens } = obterAbas();
    const linha = localizarLinhaOS(ordens, numeroOS);

    ordens.getRange(linha, 9).setValue(novoStatus);

    return "Status atualizado com sucesso!";
  } finally {
    lock.releaseLock();
  }
}

/* ATUALIZAÇÃO DE GASTOS */

function atualizarGastoOS(numeroOS, novoGasto) {
  const gasto = numero(novoGasto);

  if (!isFinite(gasto) || gasto < 0) {
    throw new Error("O gasto informado é inválido.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const { ordens } = obterAbas();
    const linha = localizarLinhaOS(ordens, numeroOS);

    ordens
      .getRange(linha, 14, 1, 2)
      .setValues([[gasto, gasto > 0 ? new Date() : ""]]);

    return "Gasto atualizado com sucesso!";
  } finally {
    lock.releaseLock();
  }
}

/* REGISTRO DE PAGAMENTO */

function registrarPagamento(numeroOS, valorPagamento, formaPagamento) {
  const valor = numero(valorPagamento);

  const formas = ["Dinheiro", "Pix", "Cartão", "Transferência"];

  if (!isFinite(valor) || valor <= 0) {
    throw new Error("O valor do pagamento é inválido.");
  }

  if (!formas.includes(formaPagamento)) {
    throw new Error("Forma de pagamento inválida.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const { ordens } = obterAbas();
    const linha = localizarLinhaOS(ordens, numeroOS);

    const dados = ordens.getRange(linha, 8, 1, 6).getValues()[0];

    const totalOS = Math.round(numero(dados[0]) * 100) / 100;
    const recebidoAnterior = Math.round(numero(dados[3]) * 100) / 100;

    if (recebidoAnterior > 0) {
      throw new Error("Esta OS já possui um pagamento registrado.");
    }

    if (totalOS <= 0) {
      throw new Error("O valor da OS precisa ser maior que zero.");
    }

    if (Math.abs(valor - totalOS) > 0.001) {
      throw new Error(
        "O pagamento deve corresponder ao valor total da OS. Não são permitidos pagamentos parciais.",
      );
    }

    ordens
      .getRange(linha, 11, 1, 3)
      .setValues([[totalOS, formaPagamento, new Date()]]);

    return "Pagamento à vista registrado com sucesso!";
  } finally {
    lock.releaseLock();
  }
}

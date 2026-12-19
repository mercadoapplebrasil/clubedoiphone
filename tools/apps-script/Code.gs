/**
 * Clube do iPhone · cadastro dos sócios (fase 1).
 * Projeto Apps Script da conta Google do Lucas, publicado como App da Web
 * (Executar como: eu · Quem pode acessar: qualquer pessoa).
 *
 * A planilha dos cadastros é PRIVADA. O id dela fica em Propriedades do script
 * (PLANILHA_ID), nunca neste arquivo: o repositório do site é público.
 *
 * Abas (criadas pelo preparar()):
 *  - Membros:  quem se cadastrou, com data e hora do aceite.
 *  - Convites: um código por venda. A loja cria com novoConvite("Nome do cliente", "iPhone 18 Pro").
 *  - Aparelhos: lançados pela loja depois da entrega (usado na fase 2, Minha área).
 */
var ABAS = {
  Membros: ["Cadastro em", "Nome", "WhatsApp", "Instagram", "Aniversário (dd/mm)", "Cidade", "Convite", "Aceitou regras e privacidade em", "Versão dos termos", "Aceita mensagens", "Situação"],
  Convites: ["Código", "Criado em", "Cliente", "Compra", "Situação", "Usado em", "WhatsApp que usou"],
  Aparelhos: ["WhatsApp do sócio", "Aparelho", "Cor", "Capacidade", "Número de série", "Data da compra", "Garantia", "Garantia até"]
};

function planilha_() {
  var id = PropertiesService.getScriptProperties().getProperty("PLANILHA_ID");
  if (!id) throw new Error("Falta a propriedade PLANILHA_ID");
  return SpreadsheetApp.openById(id);
}

/** Rodar uma vez pelo editor: cria as abas e os cabeçalhos que faltarem. */
function preparar() {
  var ss = planilha_();
  Object.keys(ABAS).forEach(function (nome) {
    var aba = ss.getSheetByName(nome) || ss.insertSheet(nome);
    if (aba.getLastRow() === 0) {
      aba.getRange(1, 1, 1, ABAS[nome].length).setValues([ABAS[nome]]).setFontWeight("bold");
      aba.setFrozenRows(1);
    }
  });
  // WhatsApp e código como texto, para não perder zero nem virar número
  ss.getSheetByName("Membros").getRange("C:C").setNumberFormat("@");
  ss.getSheetByName("Convites").getRange("A:A").setNumberFormat("@");
  ss.getSheetByName("Convites").getRange("G:G").setNumberFormat("@");
  ss.getSheetByName("Aparelhos").getRange("A:A").setNumberFormat("@");
  return "ok";
}

/** A loja cria um convite por venda. Devolve o link para mandar ao cliente. */
function novoConvite(cliente, compra) {
  var letras = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789", codigo = "";
  for (var i = 0; i < 6; i++) codigo += letras.charAt(Math.floor(Math.random() * letras.length));
  planilha_().getSheetByName("Convites").appendRow([codigo, new Date(), cliente || "", compra || "", "livre", "", ""]);
  return "https://clubedoiphone.com.br/cadastro/?c=" + codigo;
}

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function limpa_(v, max) {
  v = String(v == null ? "" : v).replace(/[\u0000-\u001f<>]/g, " ").trim().slice(0, max);
  // texto que começa com = + - @ viraria fórmula na planilha
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doGet() {
  return resposta_({ ok: true, servico: "Clube do iPhone" });
}

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return resposta_({ ok: false, erro: "Pedido inválido." }); }
  if (!d || d.acao !== "cadastro") return resposta_({ ok: false, erro: "Pedido inválido." });
  if (d.site) return resposta_({ ok: true }); // campo-isca preenchido: é robô; finge que deu certo e não grava

  var nome = limpa_(d.nome, 80), zap = String(d.whatsapp || "").replace(/\D/g, ""), convite = String(d.convite || "").toUpperCase().replace(/[^A-Z0-9]/g, "").slice(0, 12);
  if (nome.replace(/'/g, "").length < 3) return resposta_({ ok: false, erro: "Escreva seu nome completo." });
  if (zap.length < 10 || zap.length > 11) return resposta_({ ok: false, erro: "Escreva o WhatsApp com DDD, só números." });
  if (d.termos !== true) return resposta_({ ok: false, erro: "É preciso aceitar as regras e a política de privacidade." });
  if (convite.length < 4) return resposta_({ ok: false, erro: "Escreva o código do convite." });
  var dia = /^(0[1-9]|[12]\d|3[01])$/.test(d.dia) ? d.dia : "", mes = /^(0[1-9]|1[0-2])$/.test(d.mes) ? d.mes : "";

  // no máximo 5 tentativas a cada 10 minutos por WhatsApp e 60 no total
  var cache = CacheService.getScriptCache();
  var chaves = ["t:" + zap, "t:todos"], limites = [5, 60];
  for (var i = 0; i < chaves.length; i++) {
    var n = Number(cache.get(chaves[i]) || 0) + 1;
    cache.put(chaves[i], String(n), 600);
    if (n > limites[i]) return resposta_({ ok: false, erro: "Muitas tentativas. Espere alguns minutos e tente de novo." });
  }

  var trava = LockService.getScriptLock();
  try { trava.waitLock(20000); } catch (x) { return resposta_({ ok: false, erro: "O clube está ocupado. Tente de novo em instantes." }); }
  try {
    var ss = planilha_(), abaC = ss.getSheetByName("Convites"), abaM = ss.getSheetByName("Membros");
    var convites = abaC.getDataRange().getValues(), linha = -1;
    for (var r = 1; r < convites.length; r++) if (String(convites[r][0]).toUpperCase() === convite) { linha = r; break; }
    if (linha < 0) return resposta_({ ok: false, erro: "Código de convite não encontrado. Confira com a loja." });
    if (String(convites[linha][4]).toLowerCase() !== "livre") return resposta_({ ok: false, erro: "Este convite já foi usado. Fale com a loja." });
    var membros = abaM.getDataRange().getValues();
    for (var m = 1; m < membros.length; m++) if (String(membros[m][2]).replace(/\D/g, "") === zap) return resposta_({ ok: false, erro: "Este WhatsApp já está no clube. Fale com a loja se precisar de ajuda." });

    var agora = new Date();
    abaM.appendRow([agora, nome, zap, limpa_(d.instagram, 40), dia && mes ? dia + "/" + mes : "", limpa_(d.cidade, 60), convite, agora, limpa_(d.versao, 12), d.mensagens === true ? "sim" : "não", "ativo"]);
    abaC.getRange(linha + 1, 5, 1, 3).setValues([["usado", agora, zap]]);
    return resposta_({ ok: true });
  } catch (x) {
    return resposta_({ ok: false, erro: "Não deu para concluir o cadastro. Tente de novo em instantes." });
  } finally {
    trava.releaseLock();
  }
}

/**
 * Sookie Doceria — registro de pedidos e estatísticas (Google Apps Script)
 * Guarda só o que importa para o controle: sabores, quantidades, valores, bairro e tipo de recebimento.
 * NÃO guarda nome, telefone nem endereço do cliente.
 */
const PIN = "TROQUE-ESTE-PIN";   // <-- escolha uma senha sua. É ela que protege o painel.

function planilha_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function aba_(nome, cab) {
  let s = planilha_().getSheetByName(nome);
  if (!s) { s = planilha_().insertSheet(nome); s.appendRow(cab); s.setFrozenRows(1); }
  return s;
}
function pedidos_() { return aba_("Pedidos", ["Data", "Pedido", "Total", "Taxa", "Recebimento", "Bairro", "Cookies", "Minis"]); }
function itens_()   { return aba_("Itens",   ["Data", "Pedido", "Sabor", "Tipo", "Qtd", "Valor"]); }

// O site envia cada pedido para cá.
function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const agora = new Date();
    const id = String(p.id || Utilities.getUuid()).slice(0, 40);
    let cookies = 0, minis = 0;
    (p.itens || []).forEach(i => {
      cookies += Number(i.qtd) || 0;
      itens_().appendRow([agora, id, String(i.nome).slice(0, 60), "cookie", Number(i.qtd) || 0, Number(i.valor) || 0]);
    });
    (p.minis || []).forEach(i => {
      minis += Number(i.qtd) || 0;
      itens_().appendRow([agora, id, String(i.nome).slice(0, 60), "mini", Number(i.qtd) || 0, 0]);
    });
    pedidos_().appendRow([agora, id, Number(p.valor) || 0, Number(p.taxa) || 0,
      p.entrega === "Entrega" ? "Entrega" : "Retirada", String(p.bairro || "").slice(0, 60), cookies, minis]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  }
}

// O painel (admin.html) busca os números daqui, com o PIN.
function doGet(e) {
  const q = e.parameter || {};
  if (q.action !== "stats" || !q.pin || q.pin !== PIN) return json_({ ok: false, erro: "pin" });
  const dias = Number(q.days) || 0;
  const corte = dias ? new Date(Date.now() - dias * 86400000) : null;
  const tz = Session.getScriptTimeZone();

  const ped = pedidos_().getDataRange().getValues().slice(1).filter(r => !corte || r[0] >= corte);
  const it = itens_().getDataRange().getValues().slice(1).filter(r => !corte || r[0] >= corte);

  const out = { ok: true, pedidos: ped.length, faturamento: 0, taxas: 0, sabores: {}, minis: {}, dias: {}, bairros: {}, recebimento: { Retirada: 0, Entrega: 0 } };
  ped.forEach(r => {
    out.faturamento += Number(r[2]) || 0;
    out.taxas += Number(r[3]) || 0;
    out.recebimento[r[4]] = (out.recebimento[r[4]] || 0) + 1;
    if (r[4] === "Entrega" && r[5]) out.bairros[r[5]] = (out.bairros[r[5]] || 0) + 1;
    const d = Utilities.formatDate(new Date(r[0]), tz, "yyyy-MM-dd");
    out.dias[d] = (out.dias[d] || 0) + 1;
  });
  it.forEach(r => {
    const alvo = r[3] === "mini" ? out.minis : out.sabores;
    alvo[r[2]] = alvo[r[2]] || { qtd: 0, valor: 0 };
    alvo[r[2]].qtd += Number(r[4]) || 0;
    alvo[r[2]].valor += Number(r[5]) || 0;
  });
  return json_(out);
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

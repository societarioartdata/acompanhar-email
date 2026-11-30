/*
 * Acompanhar E-mail (ArtData) - painel lateral.
 * Grava a escolha na propriedade personalizada "acompanhar" do e-mail (JSON):
 *   {"v":1,"acao":"cobrar|lembrar|nenhum","prazo":3,"unidade":"dias_uteis|dias|horas",
 *    "dono":"<e-mail de quem está no Outlook>","em":"<ISO>"}
 * O robô acompanhar_emails.py lê essa propriedade no e-mail enviado (Itens Enviados).
 */
var PROPRIEDADE = "acompanhar";

function mostrar(texto, tipo) {
  var s = document.getElementById("status");
  s.className = tipo;
  s.textContent = texto;
}

function gravar(dados, mensagemOk) {
  var item = Office.context.mailbox.item;
  item.loadCustomPropertiesAsync(function (r) {
    if (r.status !== Office.AsyncResultStatus.Succeeded) {
      mostrar("Não consegui gravar a escolha: " + r.error.message, "erro");
      return;
    }
    var props = r.value;
    dados.v = 1;
    dados.dono = Office.context.mailbox.userProfile.emailAddress;
    dados.em = new Date().toISOString();
    props.set(PROPRIEDADE, JSON.stringify(dados));
    props.saveAsync(function (s) {
      if (s.status !== Office.AsyncResultStatus.Succeeded) {
        mostrar("Não consegui gravar a escolha: " + s.error.message, "erro");
        return;
      }
      mostrar(mensagemOk, "ok");
    });
  });
}

function carregarEscolha() {
  Office.context.mailbox.item.loadCustomPropertiesAsync(function (r) {
    if (r.status !== Office.AsyncResultStatus.Succeeded) return;
    var bruto = r.value.get(PROPRIEDADE);
    if (!bruto) return;
    try {
      var d = JSON.parse(bruto);
      if (d.acao === "cobrar" || d.acao === "lembrar") {
        document.querySelector('input[name="acao"][value="' + d.acao + '"]').checked = true;
        document.getElementById("prazo").value = d.prazo;
        document.getElementById("unidade").value = d.unidade;
        mostrar("Este e-mail já está marcado para acompanhar. Se mudar algo, clique em Acompanhar de novo.", "ok");
      } else if (d.acao === "nenhum") {
        mostrar("Este e-mail está marcado como desconsiderado.", "ok");
      }
    } catch (e) { /* valor estranho: ignora e deixa escolher de novo */ }
  });
}

Office.onReady(function () {
  carregarEscolha();

  document.getElementById("btnAcompanhar").onclick = function () {
    var acao = document.querySelector('input[name="acao"]:checked').value;
    var prazo = parseInt(document.getElementById("prazo").value, 10);
    var unidade = document.getElementById("unidade").value;
    if (!(prazo >= 1 && prazo <= 365)) {
      mostrar("Informe um prazo entre 1 e 365.", "erro");
      return;
    }
    var nomeUnidade = { dias_uteis: "dia(s) útil(eis)", dias: "dia(s) corrido(s)", horas: "hora(s)" }[unidade];
    var oQue = acao === "cobrar" ? "cobrar a pessoa" : "lembrar você";
    gravar({ acao: acao, prazo: prazo, unidade: unidade },
      "Pronto: se não houver resposta em " + prazo + " " + nomeUnidade + ", o robô vai " + oQue +
      ". Agora clique em Enviar.");
  };

  document.getElementById("btnDesconsiderar").onclick = function () {
    gravar({ acao: "nenhum" }, "Este e-mail não será acompanhado. Agora clique em Enviar.");
  };
});

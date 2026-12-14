/* Painel do add-in.
   1) Complementos: a pessoa acrescenta informação extra, contatos e um aviso; fica salvo na conta dela
      (roamingSettings) e é aplicado na hora no e-mail aberto.
   2) Diretório: login uma vez para ler cargo e telefones do Microsoft 365 (se configurado).
   Usa as funções de launchevent.js, carregado antes deste arquivo. */
(function () {
  var $ = function (id) { return document.getElementById(id); };
  var ROTULOS = [["nome", "Nome"], ["cargo", "Cargo"], ["departamento", "Departamento"], ["telefone", "Telefone"], ["celular", "Celular"], ["email", "E-mail"]];
  var diretorio = null; // dados vindos do Graph, quando houver

  /* ---------- Complementos ---------- */

  function linhaContato(c) {
    var div = document.createElement("div");
    div.className = "linha";
    var sel = document.createElement("select");
    ROTULOS_CONTATO.forEach(function (r) { var o = document.createElement("option"); o.value = r; o.textContent = r; sel.appendChild(o); });
    sel.value = (c && c.rotulo) || "WhatsApp";
    var inp = document.createElement("input");
    inp.type = "text"; inp.maxLength = 40; inp.placeholder = "(21) 99999-0000";
    inp.value = (c && c.valor) || "";
    [sel, inp].forEach(function (el) { el.addEventListener("input", previa); el.addEventListener("change", previa); });
    div.appendChild(sel); div.appendChild(inp);
    $("contatos").appendChild(div);
    $("addContato").hidden = $("contatos").children.length >= LIMITES.contatos;
  }

  function lerFormulario() {
    var contatos = [];
    Array.prototype.forEach.call($("contatos").children, function (l) {
      contatos.push({ rotulo: l.querySelector("select").value, valor: l.querySelector("input").value });
    });
    return limparComplementos({
      info: $("info").value,
      contatos: contatos,
      aviso: { texto: $("aviso").value, ate: $("avisoAte").value }
    });
  }

  function preencher(c) {
    $("info").value = c.info || "";
    $("contatos").innerHTML = "";
    (c.contatos || []).forEach(linhaContato);
    if (!$("contatos").children.length) linhaContato(null);
    $("aviso").value = (c.aviso && c.aviso.texto) || "";
    $("avisoAte").value = (c.aviso && c.aviso.ate) || "";
  }

  function pessoaAtual(comp) {
    var p = mesclar(dadosDoUsuario(), diretorio || {});
    p.complementos = comp;
    return p;
  }

  function previa() {
    $("infoN").textContent = $("info").value.length;
    $("avisoN").textContent = $("aviso").value.length;
    $("previaComp").innerHTML = montarAssinatura(pessoaAtual(lerFormulario()), "completa", new Date());
  }

  function status(id, texto, tipo) {
    var s = $(id);
    s.hidden = false;
    s.className = "status" + (tipo ? " " + tipo : "");
    s.textContent = texto;
  }

  function emEscrita() {
    var item = Office.context.mailbox.item;
    return !!(item && item.body && item.body.setSignatureAsync);
  }

  // Reaplica a assinatura no e-mail que está aberto agora, já com os complementos novos.
  function reaplicar(comp, cb) {
    if (!emEscrita()) { cb(false); return; }
    var item = Office.context.mailbox.item;
    var aplicar = function (tipo) {
      var html = montarAssinatura(pessoaAtual(comp), tipo, new Date());
      item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
        cb(r.status === Office.AsyncResultStatus.Succeeded);
      });
    };
    if (CONFIG.assinaturaCurtaNasRespostas !== false && item.getComposeTypeAsync) {
      item.getComposeTypeAsync(function (r) {
        var t = r.status === Office.AsyncResultStatus.Succeeded && r.value && r.value.composeType && r.value.composeType !== "newMail" ? "resposta" : "completa";
        aplicar(t);
      });
    } else aplicar("completa");
  }

  function salvar(comp) {
    $("salvar").disabled = true;
    var rs = Office.context.roamingSettings;
    if (temComplementos(comp)) rs.set("complementos", comp); else rs.remove("complementos");
    if ($("naoPerguntar").checked) rs.set("naoPerguntar", true); else rs.remove("naoPerguntar");
    rs.saveAsync(function (r) {
      $("salvar").disabled = false;
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        status("statusComp", "Não foi possível salvar agora. Tente de novo em instantes.", "erro");
        return;
      }
      try { Office.context.mailbox.item.notificationMessages.removeAsync("complementos"); } catch (e) {}
      reaplicar(comp, function (ok) {
        status("statusComp", ok
          ? "Salvo! Sua assinatura já foi atualizada neste e-mail e vale para os próximos."
          : "Salvo! Vale a partir do próximo e-mail que você escrever.", "ok");
      });
    });
  }

  /* ---------- Diretório ---------- */

  function explicarErro(erro) {
    var m = String((erro && (erro.errorCode || erro.message)) || erro);
    if (m === "naa_nao_suportado") return "Esta versão do Outlook não suporta o login do add-in. Atualize o Outlook ou use o Outlook na web.";
    if (/consent|AADSTS65001|AADSTS90094|admin/i.test(m)) return "A empresa exige que um administrador autorize este aplicativo. (" + m + ")";
    if (/AADSTS50011|redirect/i.test(m)) return "O endereço de redirecionamento do registro no Entra ID não confere com o site. (" + m + ")";
    if (/AADSTS700016|application.*not found/i.test(m)) return "O ID do aplicativo não foi encontrado no Entra ID. (" + m + ")";
    if (/user_cancelled|popup_window_error|cancel/i.test(m)) return "A janela de login foi fechada antes de terminar. Tente de novo.";
    if (/graph_403/.test(m)) return "O Microsoft Graph negou a leitura do perfil. (" + m + ")";
    return "Não foi possível ler o diretório: " + m;
  }

  function mostrarDados() {
    var final = mesclar(dadosDoUsuario(), diretorio || {});
    $("tabela").innerHTML = ROTULOS.map(function (r) {
      var k = r[0], v = final[k];
      var origem = diretorio && diretorio[k] ? "diretório" : (v ? "planilha/perfil" : "");
      return "<tr><td>" + r[1] + "</td><td>" + (v ? esc(v) + ' <span class="origem">(' + origem + ")</span>" : '<span class="vazio">vazio</span>') + "</td></tr>";
    }).join("");
  }

  function ler(interativo) {
    $("entrar").disabled = true;
    status("status", interativo ? "Abrindo o login da Microsoft…" : "Verificando…");
    lerDiretorio(interativo).then(function (g) {
      diretorio = deGraph(g);
      var faltando = ROTULOS.filter(function (r) { return r[0] !== "email" && !diretorio[r[0]]; }).map(function (r) { return r[1].toLowerCase(); });
      status("status", "Pronto! Seus e-mails usam os dados do diretório." + (faltando.length ? " Vazio no diretório: " + faltando.join(", ") + "." : ""), "ok");
      $("entrar").textContent = "Atualizar dados";
    }, function (erro) {
      if (!interativo && precisaLogin(erro)) status("status", "Clique em Entrar e autorizar para liberar a leitura do seu perfil.");
      else status("status", explicarErro(erro), "erro");
    }).then(function () { $("entrar").disabled = false; mostrarDados(); previa(); });
  }

  /* ---------- Início ---------- */

  Office.onReady(function () {
    var atual = lerComplementos();
    preencher(atual);
    try { $("naoPerguntar").checked = !!Office.context.roamingSettings.get("naoPerguntar"); } catch (e) {}
    ["info", "aviso", "avisoAte"].forEach(function (id) { $(id).addEventListener("input", previa); });
    $("addContato").addEventListener("click", function () { linhaContato(null); previa(); });
    $("salvar").addEventListener("click", function () { salvar(lerFormulario()); });
    $("limpar").addEventListener("click", function () { preencher(limparComplementos({})); previa(); salvar(limparComplementos({})); });
    previa();

    if (diretorioConfigurado()) {
      $("painelDiretorio").hidden = false;
      $("entrar").addEventListener("click", function () { ler(true); });
      ler(false);
    }
  });
})();

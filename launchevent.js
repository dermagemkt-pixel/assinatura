/*
 * Assinaturas de e-mail para o Outlook
 * Arquivo gerado pelo gerador.html. Para atualizar funcionários ou o visual,
 * use o gerador e substitua este arquivo no site onde o add-in está hospedado.
 *
 * Funcionamento: quando alguém cria, responde ou encaminha um e-mail, o Outlook
 * dispara o evento OnNewMessageCompose e este código insere a assinatura da pessoa.
 * Se o diretório estiver configurado, a biblioteca MSAL da Microsoft vem antes deste
 * trecho no arquivo e os dados são lidos do Microsoft Graph (perfil do Entra ID).
 */

var CONFIG = {
  "empresa": "Dermage",
  "cor": "#FF881B",
  "logo": "https://dermagemkt-pixel.github.io/assinatura/assets/logo.png",
  "larguraLogo": 118,
  "site": "dermage.com.br",
  "telefoneGeral": "",
  "endereco": "",
  "linkedin": "https://www.linkedin.com/company/dermage/",
  "instagram": "https://www.instagram.com/dermagebrasil",
  "tiktok": "https://www.tiktok.com/@dermagebrasil",
  "aviso": "Mensagem confidencial. Se recebida por engano, apague-a.",
  "assinaturaCurtaNasRespostas": true,
  "nomeCurto": true,
  "slogan": false,
  "mostrarEmail": false,
  "servicoImagens": "https://assinatura.dermage-mkt.workers.dev",
  "textoComoImagem": "tudo",
  "palavrasPharmage": [
    "Pharmage",
    "Magistral"
  ],
  "modelos": {
    "pharmage": {
      "empresa": "Pharmage",
      "cor": "#FF881B",
      "logo": "",
      "logoTexto": "Pharmage",
      "larguraLogo": 118,
      "site": "",
      "instagram": "",
      "tiktok": "",
      "linkedin": "",
      "campanhas": [],
      "campanhaPadrao": {
        "nome": "Pharmage",
        "imagem": "https://dermagemkt-pixel.github.io/assinatura/assets/campanhas/pharmage-campanha.png",
        "link": "",
        "alt": "Pharmage"
      }
    }
  },
  "perguntarComplementos": true,
  "icones": {
    "instagram": "https://dermagemkt-pixel.github.io/assinatura/assets/icones/instagram.png",
    "linkedin": "https://dermagemkt-pixel.github.io/assinatura/assets/icones/linkedin.png",
    "tiktok": "https://dermagemkt-pixel.github.io/assinatura/assets/icones/tiktok.png",
    "whatsapp": "https://dermagemkt-pixel.github.io/assinatura/assets/icones/whatsapp.png"
  },
  "grupo": {
    "texto": "Uma empresa",
    "nome": "Eurofarma",
    "altura": 14,
    "logo": "https://dermagemkt-pixel.github.io/assinatura/assets/eurofarma-cinza.png"
  },
  "campanhaNasRespostas": false,
  "larguraCampanha": 400,
  "campanhas": []
};
var FUNCIONARIOS = {
  "ana.souza@suaempresa.com.br": {
    "email": "ana.souza@suaempresa.com.br",
    "nome": "Ana Souza",
    "cargo": "Gerente de Marketing",
    "departamento": "Marketing",
    "telefone": "(21) 3000-0001",
    "celular": "(21) 99999-0001"
  },
  "bruno.lima@suaempresa.com.br": {
    "email": "bruno.lima@suaempresa.com.br",
    "nome": "Bruno Lima",
    "cargo": "Analista Financeiro",
    "departamento": "Financeiro",
    "telefone": "(21) 3000-0002"
  },
  "carla.mendes@suaempresa.com.br": {
    "email": "carla.mendes@suaempresa.com.br",
    "nome": "Carla Mendes",
    "cargo": "Diretora Comercial",
    "departamento": "Comercial",
    "celular": "(21) 98888-0003"
  }
};

function esc(valor) {
  return String(valor == null ? "" : valor)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function telLink(numero) {
  var limpo = String(numero || "").replace(/[^\d+]/g, "");
  return '<a href="tel:' + esc(limpo) + '" style="color:#333333;text-decoration:none;">' + esc(numero) + "</a>";
}

function urlCompleta(url) {
  url = String(url || "").trim();
  if (!url) return "";
  return /^https?:\/\//i.test(url) ? url : "https://" + url;
}

function urlSemProtocolo(url) {
  return String(url || "").replace(/^https?:\/\//i, "").replace(/\/$/, "");
}

function dataISO(d) {
  function dois(n) { return (n < 10 ? "0" : "") + n; }
  return d.getFullYear() + "-" + dois(d.getMonth() + 1) + "-" + dois(d.getDate());
}

/* ---------- Campanha vigente ----------
 * CONFIG.campanhas = [{ nome, imagem, link, alt, inicio: "AAAA-MM-DD", fim: "AAAA-MM-DD" }]
 * Vale a campanha cujo período inclui o dia em que o e-mail é escrito. Se duas se
 * sobrepõem, vence a que começou por último. Sem nenhuma vigente, usa CONFIG.campanhaPadrao.
 * Cada e-mail guarda a imagem do dia em que foi escrito (use um arquivo por campanha).
 */
function campanhaVigente(hoje) {
  var dia = dataISO(hoje || new Date());
  var lista = (CONFIG.campanhas || []).slice();
  if (CONFIG.banner && CONFIG.banner.imagem) lista.push(CONFIG.banner); // versões antigas do gerador
  var melhor = null;
  for (var i = 0; i < lista.length; i++) {
    var c = lista[i];
    if (!c || !c.imagem) continue;
    if (c.inicio && dia < c.inicio) continue;
    if (c.fim && dia > c.fim) continue;
    if (!melhor || String(c.inicio || "") >= String(melhor.inicio || "")) melhor = c;
  }
  if (melhor) return melhor;
  var padrao = CONFIG.campanhaPadrao;
  return padrao && padrao.imagem ? padrao : null;
}

/* ---------- Nome: só primeiro e último ---------- */

var SUFIXOS = ["junior", "júnior", "jr", "jr.", "filho", "neto", "sobrinho", "segundo", "terceiro", "ii", "iii"];
var PARTICULAS = ["da", "das", "de", "do", "dos", "e", "di", "du", "del", "van", "von"];

function capitalizar(nome) {
  var t = String(nome || "").replace(/\s+/g, " ").trim();
  // Só mexe em nomes escritos todos em maiúsculas ou todos em minúsculas.
  if (t !== t.toUpperCase() && t !== t.toLowerCase()) return t;
  return t.toLowerCase().split(" ").map(function (w, i) {
    if (i > 0 && PARTICULAS.indexOf(w) >= 0) return w;
    return w.split("-").map(function (x) { return x.charAt(0).toUpperCase() + x.slice(1); }).join("-");
  }).join(" ");
}

// "Ana Paula de Souza" -> { primeiro: "Ana", sobrenome: "Souza" }
// "João Pedro Santos Filho" -> { primeiro: "João", sobrenome: "Santos Filho" }
function separarNome(nomeCompleto) {
  var w = capitalizar(nomeCompleto).split(" ").filter(Boolean);
  if (!w.length) return { primeiro: "", sobrenome: "" };
  if (w.length === 1) return { primeiro: w[0], sobrenome: "" };
  var ultimo = w[w.length - 1];
  if (w.length > 2 && SUFIXOS.indexOf(ultimo.toLowerCase()) >= 0) {
    return { primeiro: w[0], sobrenome: w[w.length - 2] + " " + ultimo };
  }
  return { primeiro: w[0], sobrenome: ultimo };
}

function nomeParaAssinatura(p) {
  if (CONFIG.nomeCurto === false) return capitalizar(p.nome);
  var primeiro = String(p.primeiroNome || "").trim();
  var sobrenome = String(p.sobrenome || "").trim();
  // Mesmo que o cadastro tenha nomes do meio no Sobrenome, usa só o primeiro e o último.
  var partes = separarNome(primeiro && sobrenome ? primeiro + " " + sobrenome : p.nome);
  return [partes.primeiro, partes.sobrenome].filter(Boolean).join(" ");
}

/* ---------- Complementos que a própria pessoa preenche no painel ----------
 * Guardados nas configurações do add-in na conta dela (roamingSettings), valem em qualquer computador.
 * { info: "Marketing Manager", contatos: [{ rotulo: "WhatsApp", valor: "(21) 9..." }], aviso: { texto: "...", ate: "AAAA-MM-DD" } }
 */
var LIMITES = { info: 50, contato: 40, aviso: 90, contatos: 2 };
var ROTULOS_CONTATO = ["WhatsApp", "Ramal", "Telefone", "Celular", "E-mail"];

function limparComplementos(c) {
  c = c || {};
  var cortar = function (t, n) { return String(t || "").replace(/\s+/g, " ").trim().slice(0, n); };
  var out = { info: cortar(c.info, LIMITES.info), contatos: [], aviso: null };
  (c.contatos || []).slice(0, LIMITES.contatos).forEach(function (x) {
    var rot = ROTULOS_CONTATO.indexOf(x && x.rotulo) >= 0 ? x.rotulo : "Telefone";
    var val = cortar(x && x.valor, LIMITES.contato);
    if (val) out.contatos.push({ rotulo: rot, valor: val });
  });
  if (c.aviso && cortar(c.aviso.texto, LIMITES.aviso)) {
    out.aviso = { texto: cortar(c.aviso.texto, LIMITES.aviso), ate: /^\d{4}-\d{2}-\d{2}$/.test(c.aviso.ate || "") ? c.aviso.ate : "" };
  }
  return out;
}

function lerComplementos() {
  try { return limparComplementos(Office.context.roamingSettings.get("complementos")); } catch (e) { return limparComplementos({}); }
}

function temComplementos(c) { return !!(c && (c.info || (c.contatos && c.contatos.length) || c.aviso)); }

// Link do WhatsApp: número só com dígitos; números brasileiros (10 ou 11 dígitos) ganham o 55.
function linkWhatsApp(numero) {
  var d = String(numero || "").replace(/\D/g, "");
  if (d.length === 10 || d.length === 11) d = "55" + d;
  return "https://wa.me/" + d;
}

/* ---------- Texto como imagem (serviço da Cloudflare) ----------
 * Com CONFIG.servicoImagens preenchido, cada texto da assinatura vira uma imagem PNG com a
 * fonte Suncoast, gerada pelo serviço. A largura é calculada aqui com as mesmas medidas que o
 * serviço usa, então o layout fica exato. O texto vai como texto alternativo (alt) da imagem.
 * CONFIG.textoComoImagem: "tudo", "nome" (só nome e cargo) ou "nao".
 */
var METRICAS = {"r":{"upm":2048,"adv":{" ":399,"!":438,"\"":643,"#":1406,"$":843,"%":1703,"&":1331,"'":339,"(":546,")":546,"*":743,"+":997,",":387,"-":614,".":364,"/":790,"0":1183,"1":595,"2":927,"3":972,"4":1058,"5":964,"6":1034,"7":823,"8":1032,"9":1034,":":450,";":462,"<":923,"=":1021,">":923,"?":911,"@":2023,"A":985,"B":1032,"C":1169,"D":1343,"E":819,"F":813,"G":1230,"H":1134,"I":462,"J":677,"K":1015,"L":782,"M":1437,"N":1208,"O":1566,"P":1032,"Q":1566,"R":1005,"S":849,"T":839,"U":1118,"V":987,"W":1591,"X":954,"Y":892,"Z":894,"[":552,"\\":790,"]":552,"^":999,"_":933,"`":417,"a":913,"b":1157,"c":913,"d":1148,"e":1042,"f":643,"g":974,"h":1007,"i":413,"j":413,"k":921,"l":413,"m":1583,"n":1007,"o":1200,"p":1150,"q":1148,"r":665,"s":677,"t":700,"u":1007,"v":921,"w":1509,"x":878,"y":892,"z":823,"{":645,"|":419,"}":645,"~":1021," ":399,"¡":425,"¢":927,"£":944,"¤":1155,"¥":987,"¦":419,"§":821,"¨":573,"©":1581,"ª":632,"«":913,"¬":1024,"­":614,"®":1581,"¯":540,"°":727,"±":1044,"²":598,"³":620,"´":417,"µ":1024,"¶":1191,"·":399,"¸":354,"¹":403,"º":747,"»":913,"¼":1622,"½":1585,"¾":1796,"¿":905,"À":985,"Á":985,"Â":985,"Ã":985,"Ä":985,"Å":985,"Æ":1320,"Ç":1169,"È":819,"É":819,"Ê":819,"Ë":819,"Ì":462,"Í":462,"Î":462,"Ï":462,"Ð":1415,"Ñ":1208,"Ò":1566,"Ó":1566,"Ô":1566,"Õ":1566,"Ö":1566,"×":892,"Ø":1566,"Ù":1118,"Ú":1118,"Û":1118,"Ü":1118,"Ý":892,"Þ":1054,"ß":1079,"à":913,"á":913,"â":913,"ã":913,"ä":913,"å":913,"æ":1599,"ç":913,"è":1042,"é":1042,"ê":1042,"ë":1042,"ì":413,"í":413,"î":413,"ï":413,"ð":1148,"ñ":1007,"ò":1200,"ó":1200,"ô":1200,"õ":1200,"ö":1200,"÷":997,"ø":1200,"ù":1007,"ú":1007,"û":1007,"ü":1007,"ý":892,"þ":1150,"ÿ":892,"–":966,"—":1581,"‘":380,"’":385,"“":712,"”":716,"•":534,"…":1046,"€":1298}},"m":{"upm":2048,"adv":{" ":378,"!":468,"\"":704,"#":1427,"$":884,"%":1710,"&":1368,"'":366,"(":575,")":575,"*":749,"+":1038,",":419,"-":624,".":397,"/":833,"0":1189,"1":638,"2":962,"3":1003,"4":1105,"5":993,"6":1058,"7":856,"8":1060,"9":1058,":":473,";":485,"<":913,"=":1062,">":913,"?":925,"@":2017,"A":1030,"B":1062,"C":1167,"D":1349,"E":841,"F":825,"G":1234,"H":1159,"I":503,"J":706,"K":1075,"L":808,"M":1503,"N":1241,"O":1566,"P":1060,"Q":1566,"R":1048,"S":872,"T":854,"U":1134,"V":1036,"W":1636,"X":1015,"Y":944,"Z":915,"[":587,"\\":833,"]":587,"^":1038,"_":952,"`":454,"a":948,"b":1177,"c":915,"d":1167,"e":1052,"f":673,"g":993,"h":1032,"i":450,"j":450,"k":958,"l":450,"m":1595,"n":1032,"o":1200,"p":1167,"q":1167,"r":700,"s":694,"t":724,"u":1032,"v":962,"w":1513,"x":917,"y":927,"z":851,"{":661,"|":454,"}":661,"~":1064," ":378,"¡":458,"¢":927,"£":980,"¤":1169,"¥":1036,"¦":454,"§":864,"¨":628,"©":1574,"ª":641,"«":954,"¬":1064,"­":624,"®":1574,"¯":555,"°":731,"±":1081,"²":610,"³":630,"´":454,"µ":1050,"¶":1210,"·":425,"¸":366,"¹":421,"º":741,"»":954,"¼":1628,"½":1585,"¾":1800,"¿":917,"À":1030,"Á":1030,"Â":1030,"Ã":1030,"Ä":1030,"Å":1030,"Æ":1368,"Ç":1167,"È":841,"É":841,"Ê":841,"Ë":841,"Ì":503,"Í":503,"Î":503,"Ï":503,"Ð":1421,"Ñ":1241,"Ò":1566,"Ó":1566,"Ô":1566,"Õ":1566,"Ö":1566,"×":944,"Ø":1566,"Ù":1134,"Ú":1134,"Û":1134,"Ü":1134,"Ý":944,"Þ":1081,"ß":1122,"à":948,"á":948,"â":948,"ã":948,"ä":948,"å":948,"æ":1605,"ç":915,"è":1052,"é":1052,"ê":1052,"ë":1052,"ì":450,"í":450,"î":450,"ï":450,"ð":1159,"ñ":1032,"ò":1200,"ó":1200,"ô":1200,"õ":1200,"ö":1200,"÷":1040,"ø":1202,"ù":1032,"ú":1032,"û":1032,"ü":1032,"ý":927,"þ":1167,"ÿ":927,"–":976,"—":1591,"‘":413,"’":417,"“":788,"”":792,"•":557,"…":1161,"€":1296}},"s":{"upm":2048,"adv":{" ":366,"!":489,"\"":745,"#":1439,"$":911,"%":1712,"&":1392,"'":385,"(":595,")":595,"*":755,"+":1064,",":442,"-":630,".":419,"/":862,"0":1196,"1":669,"2":987,"3":1024,"4":1138,"5":1011,"6":1075,"7":876,"8":1079,"9":1075,":":487,";":499,"<":907,"=":1091,">":907,"?":933,"@":2013,"A":1060,"B":1083,"C":1167,"D":1351,"E":856,"F":833,"G":1239,"H":1175,"I":530,"J":727,"K":1116,"L":827,"M":1548,"N":1263,"O":1566,"P":1079,"Q":1566,"R":1075,"S":886,"T":864,"U":1146,"V":1069,"W":1665,"X":1056,"Y":976,"Z":929,"[":610,"\\":862,"]":610,"^":1064,"_":964,"`":477,"a":972,"b":1193,"c":917,"d":1179,"e":1058,"f":694,"g":1003,"h":1048,"i":475,"j":475,"k":983,"l":475,"m":1605,"n":1048,"o":1200,"p":1179,"q":1179,"r":722,"s":706,"t":741,"u":1048,"v":989,"w":1515,"x":942,"y":950,"z":872,"{":673,"|":479,"}":673,"~":1091," ":366,"¡":479,"¢":929,"£":1003,"¤":1179,"¥":1071,"¦":479,"§":892,"¨":667,"©":1570,"ª":647,"«":980,"¬":1091,"­":630,"®":1570,"¯":565,"°":733,"±":1105,"²":618,"³":638,"´":477,"µ":1067,"¶":1220,"·":442,"¸":374,"¹":432,"º":737,"»":980,"¼":1630,"½":1585,"¾":1802,"¿":927,"À":1060,"Á":1060,"Â":1060,"Ã":1060,"Ä":1060,"Å":1060,"Æ":1398,"Ç":1167,"È":856,"É":856,"Ê":856,"Ë":856,"Ì":530,"Í":530,"Î":530,"Ï":530,"Ð":1425,"Ñ":1263,"Ò":1566,"Ó":1566,"Ô":1566,"Õ":1566,"Ö":1566,"×":976,"Ø":1566,"Ù":1146,"Ú":1146,"Û":1146,"Ü":1146,"Ý":976,"Þ":1099,"ß":1153,"à":972,"á":972,"â":972,"ã":972,"ä":972,"å":972,"æ":1609,"ç":917,"è":1058,"é":1058,"ê":1058,"ë":1058,"ì":475,"í":475,"î":475,"ï":475,"ð":1165,"ñ":1048,"ò":1200,"ó":1200,"ô":1200,"õ":1200,"ö":1200,"÷":1069,"ø":1202,"ù":1048,"ú":1048,"û":1048,"ü":1048,"ý":950,"þ":1179,"ÿ":950,"–":985,"—":1599,"‘":436,"’":440,"“":839,"”":843,"•":573,"…":1236,"€":1294}}};
var PESO = { 400: "r", 500: "m", 600: "s" };

function hexSemCerquilha(c) { return String(c || "").replace(/[^0-9a-f]/gi, "").slice(0, 6) || "4B4B4D"; }

function servicoAtivo(nivel) {
  var modo = CONFIG.textoComoImagem || "nao";
  if (!CONFIG.servicoImagens || modo === "nao") return false;
  return modo === "tudo" || nivel === "nome";
}

// trechos: [{ t: "texto", peso: 400|500|600, cor: "#hex" }]; devolve <img> ou null (usa texto)
function imgTexto(trechos, tam, alt, nivel) {
  if (!servicoAtivo(nivel)) return null;
  var largura = 0, ts = [], fs = [], cs = [], textoAlt = "";
  for (var i = 0; i < trechos.length; i++) {
    var tr = trechos[i], t = String(tr.t || "").replace(/¦/g, "|"), f = PESO[tr.peso] || "r", m = METRICAS[f], soma = 0;
    for (var j = 0; j < t.length; j++) {
      var a = m.adv[t.charAt(j)];
      if (a === undefined) return null; // caractere fora da fonte: fica como texto
      soma += a;
    }
    largura += soma / m.upm * tam;
    ts.push(t); fs.push(f); cs.push(hexSemCerquilha(tr.cor)); textoAlt += t;
  }
  if (!textoAlt.replace(/\s/g, "")) return null;
  var W = Math.ceil(largura + 1);
  if (W > 520 || textoAlt.length > 140) return null;
  var src = String(CONFIG.servicoImagens).replace(/\/+$/, "") + "/t.png?t=" + encodeURIComponent(ts.join("¦")) +
    "&s=" + tam + "&h=" + alt + "&f=" + fs.join("¦") + "&c=" + cs.join("¦");
  return '<img src="' + esc(src) + '" alt="' + esc(textoAlt) + '" width="' + W + '" height="' + alt + '" style="display:block;border:0;width:' + W + "px;height:" + alt + "px;" +
    FONTE + "font-size:" + tam + "px;line-height:" + alt + "px;color:#" + cs[0] + ';">';
}

// Texto simples: imagem se o serviço estiver ligado, senão o HTML de sempre
function texto(trechos, tam, alt, nivel) {
  var img = imgTexto(trechos, tam, alt, nivel);
  if (img) return img;
  return trechos.map(function (tr) {
    return '<span style="color:' + esc(tr.cor) + ";font-weight:" + (tr.peso || 400) + ';">' + esc(tr.t) + "</span>";
  }).join("");
}

function celula(conteudo, alt, extra) {
  return '<td valign="middle" height="' + alt + '" style="vertical-align:middle;height:' + alt + "px;white-space:nowrap;" + FONTE + (extra || "") + '">' + conteudo + "</td>";
}

function linhaTabela(tds) {
  return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;"><tr>' + tds.join("") + "</tr></table>";
}

function separador(tam, alt) {
  return celula("|", alt, "padding:0 6px;color:" + COR.linha + ";font-size:" + tam + "px;line-height:" + alt + "px;");
}

function telefoneLink(numero, tam, alt, cor) {
  var limpo = String(numero || "").replace(/[^\d+]/g, "");
  return link("tel:" + limpo, texto([{ t: numero, peso: 400, cor: cor || COR.apoio }], tam, alt, "tudo"), "color:" + (cor || COR.apoio) + ";white-space:nowrap;");
}

// Contatos extras numa linha. WhatsApp aparece com o ícone na frente do número (se o ícone existir).
function htmlContatosExtras(c, tamanho, altura) {
  tamanho = tamanho || 13; altura = altura || 18;
  var icones = CONFIG.icones || {};
  var tds = [];
  (c.contatos || []).forEach(function (x, i) {
    if (i > 0) tds.push(separador(tamanho, altura));
    var estilo = "color:" + COR.apoio + ";white-space:nowrap;";
    if (x.rotulo === "WhatsApp") {
      var wa = linkWhatsApp(x.valor);
      if (icones.whatsapp) {
        tds.push(celula(link(wa, '<img src="' + esc(icones.whatsapp) + '" alt="WhatsApp" width="13" height="13" style="display:block;width:13px;height:13px;border:0;">', ""), altura, "padding:0 5px 2px 0;"));
        tds.push(celula(link(wa, texto([{ t: x.valor, peso: 400, cor: COR.apoio }], tamanho, altura, "tudo"), estilo), altura, "font-size:" + tamanho + "px;line-height:" + altura + "px;"));
      } else {
        tds.push(celula(link(wa, texto([{ t: "WhatsApp ", peso: 400, cor: COR.aviso }, { t: x.valor, peso: 400, cor: COR.apoio }], tamanho, altura, "tudo"), estilo), altura, "font-size:" + tamanho + "px;line-height:" + altura + "px;"));
      }
      return;
    }
    var conteudo = texto([{ t: x.rotulo + " ", peso: 400, cor: COR.aviso }, { t: x.valor, peso: 400, cor: COR.apoio }], tamanho, altura, "tudo");
    if (x.rotulo === "E-mail") conteudo = link("mailto:" + x.valor, conteudo, estilo);
    else if (x.rotulo !== "Ramal") conteudo = link("tel:" + String(x.valor).replace(/[^\d+]/g, ""), conteudo, estilo);
    tds.push(celula(conteudo, altura, "font-size:" + tamanho + "px;line-height:" + altura + "px;color:" + COR.apoio + ";"));
  });
  return linhaTabela(tds);
}

function avisoValido(c, hoje) {
  if (!c || !c.aviso || !c.aviso.texto) return false;
  return !c.aviso.ate || dataISO(hoje || new Date()) <= c.aviso.ate;
}

function htmlAviso(c, largura) {
  return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:separate;max-width:' + largura + 'px;"><tr>' +
    '<td bgcolor="#F4F4F4" style="background:#F4F4F4;border-radius:10px;padding:7px 12px;font-size:12px;line-height:16px;color:' + COR.grafite + ';' + FONTE + '">' + texto([{ t: c.aviso.texto, peso: 400, cor: COR.grafite }], 12, 16, "tudo") + "</td></tr></table>";
}

/* ---------- Layout (visual Dermage: grafite, laranja #FF881B, Suncoast HUM) ---------- */

var COR = { laranja: "#FF881B", grafite: "#4B4B4D", apoio: "#78787A", linha: "#E6E6E6", aviso: "#ABABAB" };
var FONTE = "font-family:'Suncoast HUM',Arial,Helvetica,sans-serif;";

function link(href, texto, estilo) {
  return '<a href="' + esc(href) + '" style="' + estilo + 'text-decoration:none;">' + texto + "</a>";
}

function telLinkCor(numero, cor) {
  var limpo = String(numero || "").replace(/[^\d+]/g, "");
  return link("tel:" + limpo, esc(numero), "color:" + cor + ";white-space:nowrap;");
}

function blocoCampanha(c, largura) {
  if (!c) return "";
  var w = largura;
  var h = Math.round(w / 4);
  var raio = Math.max(8, Math.round(w / 30));
  var img = '<img src="' + esc(c.imagem) + '" alt="' + esc(c.alt || c.nome || CONFIG.empresa || "") + '" width="' + w + '" height="' + h +
    '" style="display:block;width:' + w + 'px;max-width:100%;height:auto;border:0;border-radius:' + raio + 'px;">';
  return '<tr><td style="padding:14px 0 0 0;">' + (c.link ? '<a href="' + esc(urlCompleta(c.link)) + '" style="text-decoration:none;">' + img + "</a>" : img) + "</td></tr>";
}

/* ---------- Modelos: Dermage (padrão) e Pharmage (divisão magistral) ----------
 * CONFIG.modelos.pharmage guarda só o que muda (logo, cor, site, redes, campanhas...).
 * A pessoa usa o modelo Pharmage quando a coluna "divisão" da planilha, ou os campos
 * Empresa/Departamento do diretório, contêm uma das palavras de CONFIG.palavrasPharmage.
 */
function semAcentoMin(t) {
  t = String(t || "").toLowerCase();
  return t.normalize ? t.normalize("NFD").replace(/[\u0300-\u036f]/g, "") : t;
}

function modeloDa(p) {
  var mod = CONFIG.modelos && CONFIG.modelos.pharmage;
  if (!mod || mod.ativo === false || !p) return "";
  var palavras = (CONFIG.palavrasPharmage || ["pharmage", "magistral"]).map(semAcentoMin).filter(Boolean);
  var campos = [p.divisao, p.empresa, p.departamento].map(semAcentoMin).join(" | ");
  for (var i = 0; i < palavras.length; i++) if (campos.indexOf(palavras[i]) >= 0) return "pharmage";
  return "";
}

function comModelo(nomeModelo, fn) {
  var sobre = nomeModelo && CONFIG.modelos && CONFIG.modelos[nomeModelo];
  if (!sobre) return fn();
  var original = CONFIG, mistura = {}, k;
  for (k in original) if (Object.prototype.hasOwnProperty.call(original, k)) mistura[k] = original[k];
  for (k in sobre) if (Object.prototype.hasOwnProperty.call(sobre, k) && sobre[k] !== undefined && sobre[k] !== null && k !== "ativo") mistura[k] = sobre[k];
  CONFIG = mistura;
  try { return fn(); } finally { CONFIG = original; }
}

function montarAssinatura(p, tipo, hoje) {
  return comModelo(modeloDa(p), function () { return montarAssinaturaBase(p, tipo, hoje); });
}

function montarAssinaturaBase(p, tipo, hoje) {
  var nome = nomeParaAssinatura(p);
  var laranja = esc(CONFIG.cor || COR.laranja);
  var largura = 560; // largura máxima do bloco da assinatura
  var larguraCampanha = parseInt(CONFIG.larguraCampanha, 10) || 400;
  var cargoTexto = [p.cargo, p.departamento].filter(Boolean).join(" · ");
  var telefone = p.telefone || CONFIG.telefoneGeral;
  var comp = p.complementos || {};

  var slogan = CONFIG.slogan !== true ? "" :
    '<span style="color:' + laranja + ';">#Feitade<u style="text-underline-offset:2px;">Grandes</u></span>';

  function linhaTelefones(tam, alt) {
    var tds = [];
    if (telefone) tds.push(celula(telefoneLink(telefone, tam, alt), alt, "font-size:" + tam + "px;line-height:" + alt + "px;"));
    if (p.celular) {
      if (tds.length) tds.push(separador(tam, alt));
      tds.push(celula(telefoneLink(p.celular, tam, alt), alt, "font-size:" + tam + "px;line-height:" + alt + "px;"));
    }
    return tds.length ? linhaTabela(tds) : "";
  }

  // Respostas e encaminhamentos: versão compacta, sem logo.
  if (tipo === "resposta") {
    var curta = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="' + FONTE + 'border-collapse:collapse;">' +
      '<tr><td style="font-size:15px;line-height:18px;">' + texto([{ t: nome, peso: 500, cor: COR.grafite }], 15, 18, "nome") + "</td></tr>";
    if (cargoTexto) {
      var trechosCargo = [{ t: cargoTexto, peso: 600, cor: laranja }];
      if (CONFIG.empresa) trechosCargo.push({ t: " · " + CONFIG.empresa, peso: 400, cor: COR.apoio });
      curta += '<tr><td style="font-size:12px;line-height:15px;">' + texto(trechosCargo, 12, 15, "nome") + "</td></tr>";
    }
    if (comp.info) curta += '<tr><td style="font-size:12px;line-height:15px;">' + texto([{ t: comp.info, peso: 400, cor: COR.apoio }], 12, 15, "tudo") + "</td></tr>";
    var telsR = linhaTelefones(12, 15);
    if (telsR) curta += '<tr><td style="padding-top:3px;">' + telsR + "</td></tr>";
    if (comp.contatos && comp.contatos.length) curta += "<tr><td>" + htmlContatosExtras(comp, 12, 16) + "</td></tr>";
    if (avisoValido(comp, hoje)) curta += '<tr><td style="padding-top:8px;">' + htmlAviso(comp, 360) + "</td></tr>";
    if (CONFIG.campanhaNasRespostas) curta += blocoCampanha(campanhaVigente(hoje), Math.min(larguraCampanha, 360));
    return curta + "</table>";
  }

  // Coluna de dados
  var dados = '<div style="font-size:19px;line-height:22px;">' + texto([{ t: nome, peso: 500, cor: COR.grafite }], 19, 22, "nome") + "</div>";
  if (cargoTexto) dados += '<div style="padding-top:1px;font-size:13px;line-height:16px;">' + texto([{ t: cargoTexto, peso: 600, cor: laranja }], 13, 16, "nome") + "</div>";
  if (comp.info) dados += '<div style="font-size:12px;line-height:16px;">' + texto([{ t: comp.info, peso: 400, cor: COR.apoio }], 12, 16, "tudo") + "</div>";
  // Ritmo: identidade (nome + cargo) · 8px · contatos (linhas de 18px)
  dados += '<div style="height:8px;line-height:8px;font-size:1px;">&nbsp;</div>';
  dados += linhaTelefones(13, 18);
  if (comp.contatos && comp.contatos.length) dados += htmlContatosExtras(comp, 13, 18);
  if (p.email && CONFIG.mostrarEmail) dados += linhaTabela([celula(link("mailto:" + p.email, texto([{ t: p.email, peso: 400, cor: COR.apoio }], 13, 18, "tudo"), "color:" + COR.apoio + ";"), 18, "font-size:13px;line-height:18px;")]);
  // Redes sociais: só os ícones (PNG em assets/icones do site), com o nome como texto alternativo.
  var redes = [];
  var icones = CONFIG.icones || {};
  [["instagram", "Instagram"], ["tiktok", "TikTok"], ["linkedin", "LinkedIn"]].forEach(function (r) {
    if (!CONFIG[r[0]]) return;
    var conteudo = icones[r[0]]
      ? '<img src="' + esc(icones[r[0]]) + '" alt="' + r[1] + '" width="13" height="13" style="display:block;width:13px;height:13px;border:0;">'
      : r[1];
    // padding-bottom de 2px sobe o ícone 1px: o centro dele cai no meio das letras do site
    redes.push('<td valign="middle" height="18" style="vertical-align:middle;height:18px;padding:0 7px 2px 0;">' + link(urlCompleta(CONFIG[r[0]]), conteudo, "color:" + COR.apoio + ";font-size:11px;") + "</td>");
  });
  // Linha do site: ícones das redes, depois o site e o slogan (se ligado)
  var rodape = [];
  if (CONFIG.site) rodape.push(celula(link(urlCompleta(CONFIG.site), texto([{ t: urlSemProtocolo(CONFIG.site), peso: 600, cor: laranja }], 13, 18, "tudo"), "color:" + laranja + ";font-weight:600;"), 18, "padding:0 10px 0 0;font-size:13px;line-height:18px;"));
  if (slogan) rodape.push(celula(slogan, 18, "padding:0 10px 0 0;font-size:13px;line-height:18px;"));
  if (rodape.length && redes.length) redes[redes.length - 1] = redes[redes.length - 1].replace("padding:0 7px 2px 0;", "padding:0 9px 2px 0;");
  rodape = redes.concat(rodape);
  if (rodape.length) dados += linhaTabela(rodape);
  // "Uma empresa Eurofarma": texto pequeno + logo do grupo (ou o nome, se não houver logo)
  var grupo = CONFIG.grupo || {};
  var linhaGrupo = "";
  if (grupo.nome || grupo.logo) {
    var gh = parseInt(grupo.altura, 10) || 14;
    var marca = grupo.logo
      ? '<img src="' + esc(grupo.logo) + '" alt="' + esc(grupo.nome || "") + '" height="' + gh + '" style="display:block;height:' + gh + 'px;width:auto;border:0;">'
      : texto([{ t: grupo.nome, peso: 600, cor: COR.aviso }], 11, 14, "tudo");
    linhaGrupo = linhaTabela([
      celula(texto([{ t: grupo.texto || "Uma empresa", peso: 400, cor: COR.aviso }], 11, 14, "tudo"), 14, "padding:0 6px 0 0;font-size:11px;line-height:14px;color:" + COR.aviso + ";"),
      '<td valign="middle" style="vertical-align:middle;' + FONTE + '">' + marca + "</td>"
    ]);
  }
  if (CONFIG.endereco) dados += '<div style="padding-top:3px;font-size:11px;line-height:14px;">' + texto([{ t: CONFIG.endereco, peso: 400, cor: COR.aviso }], 11, 14, "tudo") + "</div>";

  var html = '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="' + largura + '" style="' + FONTE +
    'width:' + largura + 'px;max-width:100%;border-collapse:collapse;color:' + COR.grafite + ';">';
  html += "<tr><td>" +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;"><tr>';
  var divisoria = '<td width="1" style="width:1px;background:' + COR.linha + ';font-size:1px;line-height:1px;">&nbsp;</td>' +
    '<td valign="middle" style="vertical-align:middle;padding:0 0 0 20px;' + FONTE + '">';
  if (CONFIG.logo) {
    var lw = parseInt(CONFIG.larguraLogo, 10) || 118;
    html += '<td valign="middle" style="vertical-align:middle;padding:0 20px 0 0;">' +
      '<img src="' + esc(CONFIG.logo) + '" alt="' + esc(CONFIG.empresa || "") + '" width="' + lw + '" style="display:block;width:' + lw + 'px;height:auto;border:0;"></td>' + divisoria;
  } else if (CONFIG.logoTexto) {
    html += '<td valign="middle" style="vertical-align:middle;padding:0 20px 0 0;font-size:24px;line-height:28px;white-space:nowrap;' + FONTE + '">' +
      texto([{ t: CONFIG.logoTexto, peso: 600, cor: laranja }], 24, 28, "nome") + "</td>" + divisoria;
  } else {
    html += '<td valign="middle" style="' + FONTE + '">';
  }
  html += dados + "</td></tr></table></td></tr>";
  if (avisoValido(comp, hoje)) html += '<tr><td style="padding:12px 0 0 0;">' + htmlAviso(comp, larguraCampanha) + "</td></tr>";
  html += blocoCampanha(campanhaVigente(hoje), larguraCampanha);
  // Embaixo do banner: "Uma empresa Eurofarma" e, na mesma linha, o aviso legal
  var avisoHtml = CONFIG.aviso ? texto([{ t: CONFIG.aviso, peso: 400, cor: COR.aviso }], 10, 13, "tudo") : "";
  var tdAviso = CONFIG.aviso ? '<td valign="middle" style="vertical-align:middle;padding:0 0 0 10px;font-size:10px;line-height:13px;color:' + COR.aviso + ';' + FONTE + '">' + avisoHtml + "</td>" : "";
  if (linhaGrupo) html += '<tr><td style="padding:12px 0 0 0;">' + linhaGrupo.replace("</tr></table>", tdAviso + "</tr></table>") + "</td></tr>";
  if (CONFIG.aviso && !linhaGrupo) {
    html += '<tr><td style="padding:10px 0 0 0;font-size:10px;line-height:13px;color:' + COR.aviso + ';' + FONTE + '">' + avisoHtml + "</td></tr>";
  }
  return html + "</table>";
}

/* ---------- Dados da pessoa: perfil do Microsoft 365, planilha e diretório ---------- */

var ESCOPOS = ["User.Read"];
var GRAPH_PERFIL = "https://graph.microsoft.com/v1.0/me?$select=displayName,givenName,surname,jobTitle,department,companyName,businessPhones,mobilePhone,mail,userPrincipalName";

function copiar(obj) {
  var c = {};
  for (var k in obj) if (Object.prototype.hasOwnProperty.call(obj, k)) c[k] = obj[k];
  return c;
}

// Perfil básico do Outlook + linha da planilha (se houver).
function dadosDoUsuario() {
  var perfil = Office.context.mailbox.userProfile;
  var email = String(perfil.emailAddress || "").toLowerCase();
  var p = copiar(FUNCIONARIOS[email] || {});
  if (!p.nome) p.nome = perfil.displayName || "";
  if (!p.email) p.email = perfil.emailAddress || "";
  p.complementos = lerComplementos();
  return p;
}

function deGraph(g) {
  g = g || {};
  return {
    nome: g.displayName || "",
    primeiroNome: g.givenName || "",
    sobrenome: g.surname || "",
    cargo: g.jobTitle || "",
    departamento: g.department || "",
    empresa: g.companyName || "",
    telefone: (g.businessPhones && g.businessPhones[0]) || "",
    celular: g.mobilePhone || "",
    email: g.mail || ""
  };
}

// O diretório tem prioridade; a planilha só completa o que estiver vazio lá.
function mesclar(base, diretorio) {
  var r = copiar(base);
  for (var k in diretorio) if (diretorio[k]) r[k] = diretorio[k];
  return r;
}

function diretorioConfigurado() {
  return !!(CONFIG.clientId && typeof msal !== "undefined" && msal.createNestablePublicClientApplication);
}

function naaSuportado() {
  try {
    return !!(Office.context.requirements && Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"));
  } catch (e) { return false; }
}

var _pca = null;
function obterPca() {
  if (!_pca) {
    _pca = msal.createNestablePublicClientApplication({
      auth: { clientId: CONFIG.clientId, authority: "https://login.microsoftonline.com/common" }
    });
  }
  return _pca;
}

function precisaLogin(erro) {
  if (!erro) return false;
  if (typeof msal !== "undefined" && msal.InteractionRequiredAuthError && erro instanceof msal.InteractionRequiredAuthError) return true;
  return /interaction_required|consent_required|login_required|InteractionRequired/i.test(String(erro.name || "") + " " + String(erro.errorCode || "") + " " + String(erro.message || ""));
}

// interativo = true só no painel (lá pode abrir a janela de login). No evento, nunca.
function lerDiretorio(interativo) {
  return Promise.resolve()
    .then(function () {
      if (!diretorioConfigurado()) throw new Error("diretorio_nao_configurado");
      if (!naaSuportado()) throw new Error("naa_nao_suportado");
      return obterPca();
    })
    .then(function (pca) {
      return pca.acquireTokenSilent({ scopes: ESCOPOS }).catch(function (erro) {
        if (interativo && precisaLogin(erro)) return pca.acquireTokenPopup({ scopes: ESCOPOS });
        throw erro;
      });
    })
    .then(function (token) {
      return fetch(GRAPH_PERFIL, { headers: { Authorization: "Bearer " + token.accessToken } });
    })
    .then(function (resp) {
      if (!resp.ok) throw new Error("graph_" + resp.status);
      return resp.json();
    });
}

function comTempoLimite(promessa, ms) {
  return new Promise(function (resolve, reject) {
    var t = setTimeout(function () { reject(new Error("tempo_esgotado")); }, ms);
    promessa.then(function (v) { clearTimeout(t); resolve(v); }, function (e) { clearTimeout(t); reject(e); });
  });
}

function avisarParaEntrar(item) {
  try {
    item.notificationMessages.addAsync("assinaturaEntrar", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: "Para a assinatura usar seus dados do diretório, abra o painel Assinaturas e clique em Entrar.",
      icon: "Icon.16x16",
      persistent: false
    });
  } catch (e) {}
}

// "Está faltando algo na sua assinatura?" + "Clique aqui" (abre o painel). Só em e-mails novos,
// até a pessoa salvar algum complemento ou marcar "não perguntar mais".
function devePerguntar(pessoa) {
  if (CONFIG.perguntarComplementos === false) return false;
  try {
    if (!Office.context.requirements.isSetSupported("Mailbox", "1.10")) return false;
    if (Office.context.roamingSettings.get("naoPerguntar")) return false;
  } catch (e) { return false; }
  return !temComplementos(pessoa && pessoa.complementos);
}

function perguntarComplementos(item, depois) {
  var feito = false;
  var fim = function () { if (!feito) { feito = true; depois(); } };
  try {
    item.notificationMessages.addAsync("complementos", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: "Está faltando algo na sua assinatura?",
      icon: "Icon.16x16",
      actions: [{
        actionText: "Clique aqui",
        actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
        commandId: "assinaturasEscritaButton",
        contextData: { abrir: "complementos" }
      }]
    }, fim);
    setTimeout(fim, 1500);
  } catch (e) { fim(); }
}

function obterPessoa(item) {
  var base = dadosDoUsuario();
  if (!diretorioConfigurado()) return Promise.resolve(base);
  return comTempoLimite(lerDiretorio(false), 6000).then(
    function (g) { return mesclar(base, deGraph(g)); },
    function (erro) {
      if (precisaLogin(erro) && item) avisarParaEntrar(item);
      if (typeof console !== "undefined") console.log("Assinaturas: usando planilha/perfil.", erro && (erro.errorCode || erro.message));
      return base;
    }
  );
}

/* ---------- Evento do Outlook ---------- */

function onNewMessageComposeHandler(event) {
  var concluido = false;
  function concluir() {
    if (!concluido) { concluido = true; event.completed(); }
  }

  var diag = function (txt) {
    try {
      Office.context.mailbox.item.notificationMessages.replaceAsync("diagnostico", {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: ("Assinaturas (teste): " + txt).slice(0, 150), icon: "Icon.16x16", persistent: false
      });
    } catch (e) {}
  };
  diag("add-in acionado, montando assinatura...");
  setTimeout(concluir, 20000);

  try {
    var item = Office.context.mailbox.item;

    var aplicar = function (pessoa, tipo) {
      var html = montarAssinatura(pessoa, tipo, new Date());
      var inserir = function () {
        item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
          if (r && r.status === Office.AsyncResultStatus.Failed) diag("erro ao inserir: " + (r.error && (r.error.code + " " + r.error.message)));
          else diag("assinatura inserida.");
          if (tipo === "completa" && devePerguntar(pessoa)) perguntarComplementos(item, concluir);
          else concluir();
        });
      };
      // Desliga a assinatura própria do Outlook neste e-mail para não duplicar.
      if (item.disableClientSignatureAsync) item.disableClientSignatureAsync(function () { inserir(); });
      else inserir();
    };

    var descobrirTipo = function (cb) {
      if (CONFIG.assinaturaCurtaNasRespostas !== false && item.getComposeTypeAsync) {
        item.getComposeTypeAsync(function (r) {
          var tipo = "completa";
          if (r.status === Office.AsyncResultStatus.Succeeded && r.value && r.value.composeType && r.value.composeType !== "newMail") {
            tipo = "resposta";
          }
          cb(tipo);
        });
      } else cb("completa");
    };

    descobrirTipo(function (tipo) {
      obterPessoa(item).then(function (pessoa) {
        try { aplicar(pessoa, tipo); } catch (e) { diag("erro ao montar: " + (e && e.message)); concluir(); }
      }, function (e) { diag("erro nos dados: " + (e && e.message)); concluir(); });
    });
  } catch (e) {
    diag("erro: " + (e && e.message));
    concluir();
  }
}

if (typeof Office !== "undefined" && Office.actions) {
  try { Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler); } catch (e) {}
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { montarAssinatura: montarAssinatura, imgTexto: imgTexto, modeloDa: modeloDa, comModelo: comModelo, limparComplementos: limparComplementos, lerComplementos: lerComplementos, temComplementos: temComplementos, campanhaVigente: campanhaVigente, separarNome: separarNome, nomeParaAssinatura: nomeParaAssinatura, onNewMessageComposeHandler: onNewMessageComposeHandler, deGraph: deGraph, mesclar: mesclar, CONFIG: CONFIG, FUNCIONARIOS: FUNCIONARIOS };
}

/**
 * Funcionalidades do ract.html: modelos, relatórios, modais, pré-visualização, JSZip/templates.
 */
(function () {
  var form = null;
  /** Exposto para `app.js` poder chamar no "Baixar RACT". */
  var gerarDocxRactPublic = null;

  function qForm(name) {
    if (!form) form = document.getElementById("form-engenharia");
    if (!form) return null;
    return form.querySelector('[name="' + String(name).replace(/\\/g, "\\\\").replace(/"/g, '\\"') + '"]');
  }

  function val(name) {
    var el = qForm(name);
    if (!el) return "";
    return String(el.value || "").trim();
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function escapeXml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function replaceFirst(haystack, needle, replacement) {
    var idx = haystack.indexOf(needle);
    if (idx === -1) return haystack;
    return haystack.slice(0, idx) + replacement + haystack.slice(idx + needle.length);
  }

  function replaceAllPlain(haystack, needle, replacement) {
    if (!needle) return haystack;
    return haystack.split(needle).join(replacement);
  }

  /**
   * Substitui tokens dentro de XML do Word mesmo quando o token está "quebrado"
   * em múltiplos nós <w:t> (o que é comum no Word).
   *
   * Estratégia: parseia o XML, concatena o texto de todos os <w:t> em ordem,
   * acha ocorrências do token, e aplica a substituição alterando/limpando os nós
   * afetados (mantendo a estrutura XML válida).
   */
  function replaceTokenInWordXml(xml, token, value) {
    if (!token) return xml;
    value = value == null ? "" : String(value);

    var parser = new DOMParser();
    var doc = parser.parseFromString(xml, "application/xml");

    // Se o parser deu erro, não arriscar corromper.
    var parseErr = doc.getElementsByTagName("parsererror");
    if (parseErr && parseErr.length) return xml;

    var textEls = Array.prototype.slice.call(doc.getElementsByTagName("w:t"));
    if (!textEls.length) return xml;

    function buildMap() {
      var all = "";
      var map = [];
      for (var i = 0; i < textEls.length; i++) {
        var el = textEls[i];
        var t = el.textContent || "";
        var start = all.length;
        all += t;
        map.push({ el: el, start: start, end: all.length, text: t });
      }
      return { all: all, map: map };
    }

    function applyReplaceAt(index, len, replacement) {
      var m = buildMap();
      var start = index;
      var end = index + len;
      if (start < 0 || end > m.all.length) return false;

      // Identifica os nós afetados
      var first = -1;
      var last = -1;
      for (var i = 0; i < m.map.length; i++) {
        var it = m.map[i];
        if (first === -1 && end > it.start && start < it.end) first = i;
        if (end > it.start && start < it.end) last = i;
      }
      if (first === -1) return false;

      var firstIt = m.map[first];
      var lastIt = m.map[last];

      var prefix = "";
      var suffix = "";

      // prefixo = parte do texto do primeiro nó antes do token
      var firstOffset = Math.max(0, start - firstIt.start);
      prefix = (firstIt.text || "").slice(0, firstOffset);

      // sufixo = parte do texto do último nó depois do token
      var lastOffsetEnd = Math.max(0, end - lastIt.start);
      suffix = (lastIt.text || "").slice(lastOffsetEnd);

      // Aplica: coloca tudo no primeiro nó e limpa os intermediários
      firstIt.el.textContent = prefix + replacement + suffix;
      for (var k = first + 1; k <= last; k++) {
        m.map[k].el.textContent = "";
      }
      return true;
    }

    // Substitui todas as ocorrências do token
    while (true) {
      var m2 = buildMap();
      var idx = m2.all.indexOf(token);
      if (idx === -1) break;
      var ok = applyReplaceAt(idx, token.length, value);
      if (!ok) break;
    }

    return new XMLSerializer().serializeToString(doc);
  }

  function normalizeText(s) {
    return String(s || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function getNodeText(node) {
    if (!node) return "";
    var texts = node.getElementsByTagName("w:t");
    var out = "";
    for (var i = 0; i < texts.length; i++) out += texts[i].textContent || "";
    return out;
  }

  function setCellText(cellNode, value) {
    if (!cellNode) return;
    var texts = cellNode.getElementsByTagName("w:t");
    var v = value == null ? "" : String(value);
    if (texts.length > 0) {
      texts[0].textContent = v;
      for (var i = 1; i < texts.length; i++) texts[i].textContent = "";
      return;
    }
    var owner = cellNode.ownerDocument;
    var p = owner.createElement("w:p");
    var r = owner.createElement("w:r");
    var t = owner.createElement("w:t");
    t.textContent = v;
    r.appendChild(t);
    p.appendChild(r);
    cellNode.appendChild(p);
  }

  function applyTableLabelMapping(xml, labelValueMap) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(xml, "application/xml");
    var parseErr = doc.getElementsByTagName("parsererror");
    if (parseErr && parseErr.length) return xml;

    var rows = doc.getElementsByTagName("w:tr");
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      var cells = row.getElementsByTagName("w:tc");
      if (!cells || cells.length < 2) continue;

      var labelText = normalizeText(getNodeText(cells[0]));
      if (!labelText) continue;

      var keys = Object.keys(labelValueMap);
      for (var k = 0; k < keys.length; k++) {
        var key = keys[k];
        var keyNorm = normalizeText(key);
        if (!keyNorm) continue;
        if (labelText.indexOf(keyNorm) >= 0) {
          setCellText(cells[1], labelValueMap[key]);
          break;
        }
      }
    }

    return new XMLSerializer().serializeToString(doc);
  }

  function getDirectChildrenByTag(node, tagName) {
    var out = [];
    if (!node || !node.childNodes) return out;
    for (var i = 0; i < node.childNodes.length; i++) {
      var ch = node.childNodes[i];
      if (ch && ch.nodeType === 1 && ch.nodeName === tagName) out.push(ch);
    }
    return out;
  }

  function getRowCells(row) {
    return getDirectChildrenByTag(row, "w:tc");
  }

  function findHeaderRowIndex(rows, expectedHeaders) {
    var expected = expectedHeaders.map(normalizeText);
    for (var i = 0; i < rows.length; i++) {
      var cells = getRowCells(rows[i]);
      if (!cells.length) continue;
      var rowText = normalizeText(
        cells
          .map(function (c) {
            return getNodeText(c);
          })
          .join(" | ")
      );
      var ok = expected.every(function (h) {
        return rowText.indexOf(h) >= 0;
      });
      if (ok) return i;
    }
    return -1;
  }

  function replaceTableRowsByHeader(tbl, expectedHeaders, rowValues) {
    var rows = getDirectChildrenByTag(tbl, "w:tr");
    if (!rows.length) return false;
    var headerIdx = findHeaderRowIndex(rows, expectedHeaders);
    if (headerIdx < 0) return false;

    var headerRow = rows[headerIdx];
    var templateRow = rows[headerIdx + 1] || null;

    // Remove todas as linhas de dados existentes após o cabeçalho.
    for (var i = rows.length - 1; i > headerIdx; i--) {
      tbl.removeChild(rows[i]);
    }

    var rowsToWrite = (rowValues || []).length ? rowValues : [[]];
    for (var r = 0; r < rowsToWrite.length; r++) {
      var sourceRow = templateRow || headerRow;
      var newRow = sourceRow.cloneNode(true);
      var cells = getRowCells(newRow);
      var vals = rowsToWrite[r] || [];
      for (var c = 0; c < cells.length; c++) {
        setCellText(cells[c], vals[c] == null ? "" : String(vals[c]));
      }
      tbl.appendChild(newRow);
    }
    return true;
  }

  function applyRactDynamicTables(xml, historicoRows, registroRows, fluigValue) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(xml, "application/xml");
    var parseErr = doc.getElementsByTagName("parsererror");
    if (parseErr && parseErr.length) return xml;

    var historicoData = (historicoRows || [])
      .filter(function (r) {
        return r && (r.ref || r.aval || r.data || r.det);
      })
      .map(function (r) {
        return [r.ref || "", r.aval || "", r.data || "", r.det || "", fluigValue || ""];
      });

    var registroData = (registroRows || [])
      .filter(function (r) {
        return r && (r.requisito || r.avaliacao || r.observacoes);
      })
      .map(function (r) {
        return [r.requisito || "", r.avaliacao || "", r.observacoes || ""];
      });

    var tables = doc.getElementsByTagName("w:tbl");
    for (var i = 0; i < tables.length; i++) {
      var tbl = tables[i];
      var tblText = normalizeText(getNodeText(tbl));

      // Tabela "Informações Gerais da Avaliação"
      if (
        tblText.indexOf("ref.") >= 0 &&
        tblText.indexOf("historico de avaliacoes") >= 0 &&
        tblText.indexOf("detalhes da avaliacao") >= 0
      ) {
        replaceTableRowsByHeader(
          tbl,
          ["ref", "historico de avaliacoes", "data", "detalhes da avaliacao", "fluig"],
          historicoData
        );
        continue;
      }

      // Tabela "Registro da avaliação"
      if (
        tblText.indexOf("requisito") >= 0 &&
        tblText.indexOf("avaliacao") >= 0 &&
        tblText.indexOf("observacoes") >= 0
      ) {
        replaceTableRowsByHeader(tbl, ["requisito", "avaliacao", "observacoes"], registroData);
      }
    }

    return new XMLSerializer().serializeToString(doc);
  }

  window.addModeloRact = function addModeloRact() {
    var host = document.getElementById("modelos-ract");
    if (!host) return;
    var div = document.createElement("div");
    div.className = "modelo-item";
    div.innerHTML =
      '<div class="modelo-linha">' +
      '<div class="col-modelo">' +
      '<label>Nome do modelo <span class="char-count">0/100</span></label>' +
      '<input type="text" class="modelo-nome-input" name="Modelos[]" placeholder="Nome do modelo" maxlength="100" />' +
      "</div>" +
      '<div class="col-codigo">' +
      "<label>Código de barras</label>" +
      '<input type="text" class="modelo-codigo" name="modeloCodigo[]" placeholder="Código de barras" />' +
      "</div>" +
      '<button type="button" class="add modelo-remove">X</button>' +
      "</div>" +
      '<div class="desc-tecnica-wrap">' +
      '<label>Descrição técnica <span class="char-count">0/200</span></label>' +
      '<textarea class="modelo-descricao" name="modeloDesc[]" maxlength="200" placeholder="Máx. 200 caracteres"></textarea>' +
      "</div>";

    var nomeInput = div.querySelector(".modelo-nome-input");
    var countNome = div.querySelector(".col-modelo .char-count");
    nomeInput.addEventListener("input", function () {
      if (countNome) countNome.textContent = nomeInput.value.length + "/100";
    });
    var ta = div.querySelector(".modelo-descricao");
    var countDesc = div.querySelector(".desc-tecnica-wrap .char-count");
    ta.addEventListener("input", function () {
      if (countDesc) countDesc.textContent = ta.value.length + "/200";
    });
    div.querySelector(".modelo-remove").addEventListener("click", function () {
      if (host.querySelectorAll(".modelo-item").length > 1) div.remove();
    });
    host.appendChild(div);
  };

  window.addRelatorioEnsaio = function addRelatorioEnsaio() {
    var host = document.getElementById("relatorios-ensaio");
    if (!host) return;
    var div = document.createElement("div");
    div.className = "modelo-item relatorio-item";
    div.innerHTML =
      '<div class="modelo-linha" style="align-items:flex-start;">' +
      "<div style=\"flex:1;\">" +
      '<div class="row">' +
      '<div class="col"><label>Nº de relatório</label><input type="text" class="relatorio-numero" name="relatorioNumero[]" /></div>' +
      '<div class="col"><label>Laboratório</label><input type="text" class="relatorio-laboratorio" name="relatorioLab[]" /></div>' +
      "</div>" +
      '<div class="row">' +
      '<div class="col"><label>Norma</label><input type="text" class="relatorio-norma" name="relatorioNorma[]" /></div>' +
      '<div class="col"><label>Data da emissão</label><input type="text" class="relatorio-data" name="relatorioData[]" /></div>' +
      "</div>" +
      "</div>" +
      '<button type="button" class="add relatorio-remove">X</button>' +
      "</div>";
    div.querySelector(".relatorio-remove").addEventListener("click", function () {
      div.remove();
    });
    host.appendChild(div);
  };

  function syncDetentorSecao() {
    var cb = document.getElementById("ract-detentor-check");
    var sec = document.getElementById("ract-detentor-secao");
    if (!cb || !sec) return;
    var show = cb.checked;
    sec.style.display = show ? "block" : "none";
    sec.querySelectorAll("input, textarea, select").forEach(function (el) {
      el.disabled = !show;
    });
  }

  var DETALHES_HISTORICO_OPCOES = [
    "Não houve pendencia. Ver registro de avaliação para mais detalhes",
    "Houve pendencia. Ver registro de avaliação para mais detalhes",
  ];

  function labelHistoricoOrdem(n) {
    if (n === 1) return "Avaliação Inicial";
    if (n === 2) return "Segunda Avaliação";
    if (n === 3) return "Terceira Avaliação";
    return n + "ª Avaliação";
  }

  function criarSelectRefHistorico() {
    var sel = document.createElement("select");
    sel.name = "histRef[]";
    sel.setAttribute("aria-label", "Ref.");
    for (var i = 0; i <= 50; i++) {
      var o = document.createElement("option");
      o.value = String(i);
      o.textContent = String(i);
      sel.appendChild(o);
    }
    return sel;
  }

  function criarSelectHistoricoOrdem() {
    var sel = document.createElement("select");
    sel.name = "histAval[]";
    sel.setAttribute("aria-label", "Histórico");
    for (var n = 1; n <= 50; n++) {
      var o = document.createElement("option");
      var t = labelHistoricoOrdem(n);
      o.value = t;
      o.textContent = t;
      sel.appendChild(o);
    }
    return sel;
  }

  function criarSelectDetalhesHistorico() {
    var sel = document.createElement("select");
    sel.name = "histDet[]";
    sel.setAttribute("aria-label", "Detalhes");
    DETALHES_HISTORICO_OPCOES.forEach(function (texto) {
      var o = document.createElement("option");
      o.value = texto;
      o.textContent = texto;
      sel.appendChild(o);
    });
    return sel;
  }

  window.addHistoricoAvaliacao = function addHistoricoAvaliacao() {
    var host = document.getElementById("historico-avaliacoes");
    if (!host) return;
    var div = document.createElement("div");
    div.className = "modelo-item historico-item";
    var row = document.createElement("div");
    row.className = "row historico-item-linha";

    var cRef = document.createElement("div");
    cRef.className = "col historico-col";
    var lbRef = document.createElement("label");
    lbRef.textContent = "Ref.";
    var selRef = criarSelectRefHistorico();
    cRef.appendChild(lbRef);
    cRef.appendChild(selRef);

    var cData = document.createElement("div");
    cData.className = "col historico-col";
    var lbData = document.createElement("label");
    lbData.textContent = "Data";
    var inpData = document.createElement("input");
    inpData.type = "text";
    inpData.name = "histData[]";
    inpData.placeholder = "Data";
    inpData.autocomplete = "off";
    cData.appendChild(lbData);
    cData.appendChild(inpData);

    var cHist = document.createElement("div");
    cHist.className = "col historico-col historico-col-wide";
    var lbHist = document.createElement("label");
    lbHist.textContent = "Histórico";
    var selHist = criarSelectHistoricoOrdem();
    cHist.appendChild(lbHist);
    cHist.appendChild(selHist);

    var cDet = document.createElement("div");
    cDet.className = "col historico-col historico-col-wide";
    var lbDet = document.createElement("label");
    lbDet.textContent = "Detalhes";
    var selDet = criarSelectDetalhesHistorico();
    cDet.appendChild(lbDet);
    cDet.appendChild(selDet);

    var cBtn = document.createElement("div");
    cBtn.className = "historico-col-acao";
    var btn = document.createElement("button");
    btn.type = "button";
    btn.className = "add btn-remover-historico";
    btn.textContent = "Remover";
    cBtn.appendChild(btn);

    row.appendChild(cRef);
    row.appendChild(cData);
    row.appendChild(cHist);
    row.appendChild(cDet);
    row.appendChild(cBtn);
    div.appendChild(row);

    btn.addEventListener("click", function () {
      if (host.querySelectorAll(".historico-item").length > 1) {
        div.remove();
      }
    });

    host.appendChild(div);

    var num = host.querySelectorAll(".historico-item").length;
    var idxHist = Math.min(Math.max(0, num - 1), 49);
    selHist.selectedIndex = idxHist;
    var idxRef = Math.min(Math.max(0, num - 1), 50);
    selRef.selectedIndex = idxRef;
    selDet.selectedIndex = 0;
  };

  function coletarHistoricoAvaliacoes() {
    var rows = [];
    document.querySelectorAll("#historico-avaliacoes .historico-item").forEach(function (item) {
      var ref = item.querySelector('[name="histRef[]"]');
      var aval = item.querySelector('[name="histAval[]"]');
      var dt = item.querySelector('[name="histData[]"]');
      var det = item.querySelector('[name="histDet[]"]');
      rows.push({
        ref: ref ? ref.value.trim() : "",
        aval: aval ? aval.value.trim() : "",
        data: dt ? dt.value.trim() : "",
        det: det ? String(det.value || "").trim() : "",
      });
    });
    return rows;
  }

  var REGISTROS_DISPONIVEIS = ["RT", "Coleta de Amostras", "Relatório de Ensaios", "Auditoria", "Tratamento de Reclamação"];
  /** Requisitos do Registro da avaliação por situação (textos iguais aos da lista completa). */
  var REQUISITOS_MANUTENCAO = ["RT", "Coleta de Amostras", "Relatório de Ensaios", "Tratamento de Reclamação"];
  var REQUISITOS_REVISAO = ["RT", "Relatório de Ensaios", "Tratamento de Reclamação"];
  var REGISTRO_AVALIACAO_CACHE = [];

  function valoresSituacaoCertMarcados() {
    var v = [];
    document.querySelectorAll("input[name='situacaoCert']:checked").forEach(function (c) {
      v.push(c.value);
    });
    return v;
  }

  /** Linhas visíveis na tabela conforme checkboxes de situação; Inicial = todos; só Manutenção/Revisão filtra; outras combinações → todos. */
  function requisitosVisiveisRegistro() {
    var marcados = valoresSituacaoCertMarcados();
    if (marcados.indexOf("Inicial") >= 0) {
      return REGISTROS_DISPONIVEIS.slice();
    }
    var incluir = {};
    if (marcados.indexOf("Manutenção") >= 0) {
      REQUISITOS_MANUTENCAO.forEach(function (r) {
        incluir[r] = true;
      });
    }
    if (marcados.indexOf("Revisão") >= 0) {
      REQUISITOS_REVISAO.forEach(function (r) {
        incluir[r] = true;
      });
    }
    var filtrados = REGISTROS_DISPONIVEIS.filter(function (r) {
      return incluir[r];
    });
    if (filtrados.length === 0) {
      return REGISTROS_DISPONIVEIS.slice();
    }
    return filtrados;
  }

  function corClasseAvaliacao(valor) {
    if (valor === "Conforme" || valor === "Não aplicável") return "tag-verde";
    if (valor === "Não conforme" || valor === "Pendente") return "tag-vermelha";
    return "";
  }

  function capturarRegistroAvaliacao() {
    var linhas = [];
    var corpo = document.querySelector("#registro-tabela tbody");
    if (!corpo) return linhas;
    corpo.querySelectorAll("tr").forEach(function (tr) {
      if (tr.classList.contains("registro-tr-add")) return;
      var selReq = tr.querySelector("td:nth-child(1) select");
      var requisito = selReq ? selReq.value : tr.getAttribute("data-requisito") || "";
      var selAval = tr.querySelector("td:nth-child(2) select");
      var txtObs = tr.querySelector("td:nth-child(3) textarea");
      var avaliacao = selAval ? selAval.value : "";
      var obs = txtObs ? txtObs.value : "";
      if (requisito || avaliacao || obs) {
        linhas.push({ requisito: requisito, avaliacao: avaliacao, observacoes: obs });
      }
    });
    REGISTRO_AVALIACAO_CACHE = linhas;
    return linhas;
  }

  var AVAL_OPTS = ["Conforme", "Não conforme", "Pendente", "Não aplicável"];

  /** slotNome: string = linha-base da situação; null = linha extra (+). */
  function appendLinhaRegistro(corpo, prev, slotNome) {
    prev = prev || {};
    var tr = document.createElement("tr");
    if (slotNome != null) {
      tr.setAttribute("data-requisito", slotNome);
    } else {
      tr.classList.add("registro-linha-extra");
    }
    var reqEscolhido =
      prev.requisito && REGISTROS_DISPONIVEIS.indexOf(prev.requisito) >= 0
        ? prev.requisito
        : slotNome != null
          ? slotNome
          : requisitosVisiveisRegistro()[0] || REGISTROS_DISPONIVEIS[0];

    var tdReg = document.createElement("td");
    var selReg = document.createElement("select");
    selReg.className = "registro-requisito-select";
    selReg.setAttribute("aria-label", "Requisito");
    REGISTROS_DISPONIVEIS.forEach(function (optNome) {
      var o = document.createElement("option");
      o.value = optNome;
      o.textContent = optNome;
      if (optNome === reqEscolhido) o.selected = true;
      selReg.appendChild(o);
    });
    tdReg.appendChild(selReg);

    var tdAval = document.createElement("td");
    var selAval = document.createElement("select");
    AVAL_OPTS.forEach(function (opt) {
      var o = document.createElement("option");
      o.value = opt;
      o.textContent = opt;
      selAval.appendChild(o);
    });
    var spanTag = document.createElement("div");
    spanTag.className = "tag-avaliacao";
    selAval.addEventListener("change", function () {
      var v = this.value;
      spanTag.textContent = v;
      spanTag.className = "tag-avaliacao " + corClasseAvaliacao(v);
    });
    var inicial =
      prev.avaliacao && AVAL_OPTS.indexOf(prev.avaliacao) >= 0 ? prev.avaliacao : "Pendente";
    selAval.value = inicial;
    spanTag.textContent = inicial;
    spanTag.className = "tag-avaliacao " + corClasseAvaliacao(inicial);
    tdAval.appendChild(selAval);
    tdAval.appendChild(spanTag);

    var tdObs = document.createElement("td");
    var txt = document.createElement("textarea");
    txt.rows = 2;
    txt.style.width = "100%";
    if (prev.observacoes) txt.value = prev.observacoes;
    tdObs.appendChild(txt);

    var tdAcoes = document.createElement("td");
    tdAcoes.className = "registro-td-acoes";
    var btnApagar = document.createElement("button");
    btnApagar.type = "button";
    btnApagar.className = "botao registro-btn-apagar";
    btnApagar.textContent = "Apagar";
    btnApagar.setAttribute("aria-label", "Apagar esta linha do registro");
    btnApagar.addEventListener("click", function () {
      tr.remove();
    });
    tdAcoes.appendChild(btnApagar);

    tr.appendChild(tdReg);
    tr.appendChild(tdAval);
    tr.appendChild(tdObs);
    tr.appendChild(tdAcoes);

    var addTr = corpo.querySelector(".registro-tr-add");
    if (addTr) corpo.insertBefore(tr, addTr);
    else corpo.appendChild(tr);
  }

  function anexarLinhaBotaoAdicionar(corpo) {
    var tr = document.createElement("tr");
    tr.className = "registro-tr-add";
    var td = document.createElement("td");
    td.colSpan = 4;
    var btn = document.createElement("button");
    btn.type = "button";
    btn.className = "add";
    btn.textContent = "+";
    btn.setAttribute("aria-label", "Adicionar linha ao registro");
    btn.addEventListener("click", function () {
      var vis = requisitosVisiveisRegistro();
      var defReq = vis.length ? vis[0] : REGISTROS_DISPONIVEIS[0];
      appendLinhaRegistro(corpo, { requisito: defReq, avaliacao: "Pendente", observacoes: "" }, null);
    });
    td.appendChild(btn);
    tr.appendChild(td);
    corpo.appendChild(tr);
  }

  function remontarCorpoRegistro(corpo, allRows) {
    var listaBase = requisitosVisiveisRegistro();
    var pool = (allRows || []).slice();
    var defaultsData = [];
    listaBase.forEach(function (nome) {
      var idx = pool.findIndex(function (r) {
        return r.requisito === nome;
      });
      if (idx >= 0) {
        defaultsData.push(pool[idx]);
        pool.splice(idx, 1);
      } else {
        defaultsData.push({ requisito: nome, avaliacao: "", observacoes: "" });
      }
    });
    corpo.innerHTML = "";
    listaBase.forEach(function (nome, i) {
      appendLinhaRegistro(corpo, defaultsData[i], nome);
    });
    pool.forEach(function (prev) {
      appendLinhaRegistro(corpo, prev, null);
    });
    anexarLinhaBotaoAdicionar(corpo);
  }

  function situacoesSelecionadas() {
    var arr = [];
    document.querySelectorAll("input[name='situacaoCert']:checked").forEach(function (c) {
      if (c.value === "Outro") {
        var outro = val("situacaoOutroTexto");
        arr.push(outro ? "Outro: " + outro : "Outro");
      } else {
        arr.push(c.value);
      }
    });
    return arr;
  }

  function coletarRelatorios() {
    var relatorios = [];
    document.querySelectorAll("#relatorios-ensaio .relatorio-item").forEach(function (item) {
      var n = item.querySelector(".relatorio-numero");
      var lab = item.querySelector(".relatorio-laboratorio");
      var norma = item.querySelector(".relatorio-norma");
      var data = item.querySelector(".relatorio-data");
      relatorios.push({
        numero: n ? n.value.trim() : "",
        laboratorio: lab ? lab.value.trim() : "",
        norma: norma ? norma.value.trim() : "",
        data: data ? data.value.trim() : "",
      });
    });
    return relatorios;
  }

  function coletarModelosNomes() {
    var modelos = [];
    document.querySelectorAll("#modelos-ract .modelo-item").forEach(function (item) {
      var nome = item.querySelector(".modelo-nome-input");
      var codigo = item.querySelector(".modelo-codigo");
      modelos.push({
        nome: nome ? nome.value.trim() : "",
        codigo: codigo ? codigo.value.trim() : "",
      });
    });
    return modelos;
  }

  function buildPreviewHtml() {
    var solicitanteRazao = val("SolicitanteRazaoSocial");
    var solicitanteCnpj = val("SolicitanteCNPJ");
    var solicitanteEndereco = val("SolicitanteEndereco");
    var solicitanteCep = val("SolicitanteCEP");
    var solicitantePais = val("SolicitantePais");

    var fabricanteRazao = val("FabricanteRazaoSocial");
    var fabricanteCnpj = val("FabricanteCNPJ");
    var fabricanteEndereco = val("FabricanteEndereco");
    var fabricanteCep = val("FabricanteCEP");
    var fabricantePais = val("FabricantePais");

    var escopo = val("Escopo");
    var portaria = val("Portaria");
    var familia = val("Familia");
    var marca = val("Marca");
    var modeloProduto = val("ModeloProduto");
    var normaPrincipal = val("NormaPrincipal");
    var normaSec = val("NormaSecundaria");

    var dataAuditoria = val("DataAuditoria");
    var situacoes = situacoesSelecionadas();
    var relatorios = coletarRelatorios();
    var modelos = coletarModelosNomes();

    var normas = [normaPrincipal, normaSec].filter(Boolean).join(" / ");
    var nomesModelos = modelos
      .map(function (m) {
        return m.nome;
      })
      .filter(Boolean);
    var modeloRef = modeloProduto || nomesModelos[0] || "";
    var familiaModelo = [familia, modeloRef].filter(Boolean).join(" - ");

    var solicitanteLinha2 = [solicitanteEndereco, solicitantePais].filter(Boolean).join(", ");
    if (solicitanteCep) solicitanteLinha2 += (solicitanteLinha2 ? ", " : "") + "CEP: " + solicitanteCep;

    var fabricanteLinha2 = [fabricanteEndereco, fabricantePais].filter(Boolean).join(", ");
    if (fabricanteCep) fabricanteLinha2 += (fabricanteLinha2 ? ", " : "") + "CEP: " + fabricanteCep;

    var tipoProd = document.querySelector('input[name="tipoProduto"]:checked');
    var produtoLinha = [marca, familia, tipoProd ? tipoProd.value : ""].filter(Boolean).join(" — ");
    if (modeloRef) produtoLinha += (produtoLinha ? " — " : "") + "Ref.: " + modeloRef;

    var html = "";
    html += "<h2>Relatório de Avaliação da Conformidade Técnica - RACT</h2>";
    html += "<h4>Informações gerais do solicitante/fabricante</h4>";
    html += "<table class='preview-table'><tbody>";
    html +=
      "<tr><th style='width:26%'>Solicitante</th><td><strong>" +
      escapeHtml(solicitanteRazao) +
      "</strong><br>" +
      escapeHtml(solicitanteLinha2) +
      "<br>CNPJ: " +
      escapeHtml(solicitanteCnpj) +
      "</td></tr>";
    html +=
      "<tr><th>Fabricante</th><td><strong>" +
      escapeHtml(fabricanteRazao) +
      "</strong><br>" +
      escapeHtml(fabricanteLinha2) +
      "<br>CNPJ: " +
      escapeHtml(fabricanteCnpj) +
      "</td></tr>";

    var detCb = document.getElementById("ract-detentor-check");
    if (detCb && detCb.checked) {
      var dr = val("DetentorTecnologiaRazaoSocial");
      var de = val("DetentorTecnologiaEndereco");
      var dp = val("DetentorTecnologiaPais");
      var dc = val("DetentorTecnologiaCEP");
      var dnj = val("DetentorTecnologiaCNPJ");
      var linhaD = [de, dp].filter(Boolean).join(", ");
      if (dc) linhaD += (linhaD ? ", " : "") + "CEP: " + dc;
      html +=
        "<tr><th>Detentor da tecnologia</th><td><strong>" +
        escapeHtml(dr) +
        "</strong><br>" +
        escapeHtml(linhaD) +
        "<br>CNPJ: " +
        escapeHtml(dnj) +
        "</td></tr>";
    }

    html += "</tbody></table>";

    html += "<h4>Informações gerais do produto/serviço</h4>";
    html += "<table class='preview-table'><tbody>";
    html += "<tr><th style='width:26%'>Escopo</th><td>" + escapeHtml(escopo) + "</td></tr>";
    html += "<tr><th>Portaria</th><td>" + escapeHtml(portaria) + "</td></tr>";
    html += "<tr><th>Produto/serviço</th><td>" + escapeHtml(produtoLinha) + "</td></tr>";
    html += "<tr><th>Família / modelo</th><td>" + escapeHtml(familiaModelo) + "</td></tr>";
    html += "<tr><th>Normas aplicáveis</th><td>" + escapeHtml(normas) + "</td></tr>";
    html += "</tbody></table>";

    html += "<h4>Informações gerais de certificação</h4>";
    html += "<table class='preview-table'><tbody>";
    html += "<tr><th style='width:26%'>Situação de certificação</th><td>" + escapeHtml(situacoes.join(", ")) + "</td></tr>";
    html += "<tr><th>Número do processo</th><td>" + escapeHtml(val("NumeroProcesso")) + "</td></tr>";
    html += "<tr><th>Fluig</th><td>" + escapeHtml(val("Fluig")) + "</td></tr>";
    html += "<tr><th>Data de auditoria</th><td>" + escapeHtml(dataAuditoria) + "</td></tr>";
    html += "</tbody></table>";

    if (relatorios.length) {
      html += "<h4>Relatórios de ensaio</h4>";
      html +=
        "<table class='preview-table'><thead><tr><th>Nº</th><th>Laboratório</th><th>Norma</th><th>Data</th></tr></thead><tbody>";
      relatorios.forEach(function (r) {
        html +=
          "<tr><td>" +
          escapeHtml(r.numero) +
          "</td><td>" +
          escapeHtml(r.laboratorio) +
          "</td><td>" +
          escapeHtml(r.norma) +
          "</td><td>" +
          escapeHtml(r.data) +
          "</td></tr>";
      });
      html += "</tbody></table>";
    }

    var registros = capturarRegistroAvaliacao();
    if (registros.length) {
      html += "<h4>Registro da avaliação</h4>";
      html +=
        "<table class='preview-table'><thead><tr><th>Requisito</th><th>Avaliação</th><th>Observações</th></tr></thead><tbody>";
      registros.forEach(function (r) {
        html +=
          "<tr><td>" +
          escapeHtml(r.requisito) +
          "</td><td>" +
          escapeHtml(r.avaliacao) +
          "</td><td>" +
          escapeHtml(r.observacoes) +
          "</td></tr>";
      });
      html += "</tbody></table>";
    }

    var historicoRows = coletarHistoricoAvaliacoes();
    var temHistorico = historicoRows.some(function (r) {
      return r.ref || r.aval || r.data || r.det;
    });
    if (temHistorico) {
      html += "<h4>Avaliações</h4>";
      html +=
        "<table class='preview-table'><thead><tr><th>Ref.</th><th>Data</th><th>Histórico</th><th>Detalhes</th></tr></thead><tbody>";
      historicoRows.forEach(function (r) {
        if (r.ref || r.aval || r.data || r.det) {
          html +=
            "<tr><td>" +
            escapeHtml(r.ref) +
            "</td><td>" +
            escapeHtml(r.data) +
            "</td><td>" +
            escapeHtml(r.aval) +
            "</td><td>" +
            escapeHtml(r.det) +
            "</td></tr>";
        }
      });
      html += "</tbody></table>";
    }

    if (val("ObservacoesGerais")) {
      html += "<h4>Observações</h4><p class='preview-muted'>" + escapeHtml(val("ObservacoesGerais")) + "</p>";
    }

    return html;
  }

  function buildCertPreviewHtml() {
    var escopo = val("Escopo");
    var portaria = val("Portaria");
    var marca = val("Marca");
    var familia = val("Familia");
    var normaPrincipal = val("NormaPrincipal");
    var normaSec = val("NormaSecundaria");
    var normas = [normaPrincipal, normaSec].filter(Boolean).join(" / ");
    var numeroCert = val("CertNumero");
    var revisaoCert = val("CertRevisao");
    var dataEmissao = val("CertDataEmissao");
    var validade = val("CertValidade");
    var solicitanteRazao = val("SolicitanteRazaoSocial");
    var solicitanteCnpj = val("SolicitanteCNPJ");
    var solicitanteEndereco = val("SolicitanteEndereco");
    var solicitanteCep = val("SolicitanteCEP");
    var solicitantePais = val("SolicitantePais");
    var solicitanteLinha2 = [solicitanteEndereco, solicitantePais].filter(Boolean).join(", ");
    if (solicitanteCep) solicitanteLinha2 += (solicitanteLinha2 ? ", " : "") + "CEP: " + solicitanteCep;

    var html = "";
    html += "<h2>Pré-visualização do certificado</h2>";
    html += "<table class='preview-table'><tbody>";
    html += "<tr><th style='width:30%'>Nº do certificado</th><td>" + escapeHtml(numeroCert) + "</td></tr>";
    html += "<tr><th>Revisão</th><td>" + escapeHtml(revisaoCert) + "</td></tr>";
    html += "<tr><th>Data de emissão</th><td>" + escapeHtml(dataEmissao) + "</td></tr>";
    html += "<tr><th>Validade</th><td>" + escapeHtml(validade) + "</td></tr>";
    html += "</tbody></table>";
    html += "<h4>Solicitante</h4><table class='preview-table'><tbody>";
    html += "<tr><th style='width:30%'>Razão social</th><td>" + escapeHtml(solicitanteRazao) + "</td></tr>";
    html += "<tr><th>Endereço</th><td>" + escapeHtml(solicitanteLinha2) + "</td></tr>";
    html += "<tr><th>CNPJ</th><td>" + escapeHtml(solicitanteCnpj) + "</td></tr>";
    html += "</tbody></table>";
    html += "<h4>Produto</h4><table class='preview-table'><tbody>";
    html += "<tr><th style='width:30%'>Escopo</th><td>" + escapeHtml(escopo) + "</td></tr>";
    html += "<tr><th>Portaria</th><td>" + escapeHtml(portaria) + "</td></tr>";
    html += "<tr><th>Marca</th><td>" + escapeHtml(marca) + "</td></tr>";
    html += "<tr><th>Família</th><td>" + escapeHtml(familia) + "</td></tr>";
    html += "<tr><th>Normas aplicáveis</th><td>" + escapeHtml(normas) + "</td></tr>";
    html += "</tbody></table>";
    return html;
  }

  function buildConfPreviewHtml() {
    var html = "<h2>Pré-visualização — confirmação</h2>";
    html += "<table class='preview-table'><tbody>";
    html += "<tr><th style='width:36%'>Próximo acompanhamento até</th><td>" + escapeHtml(val("ConfProximoAcompanhamento")) + "</td></tr>";
    html += "<tr><th>Periodicidade</th><td>" + escapeHtml(val("ConfPeriodicidade")) + "</td></tr>";
    html += "<tr><th>Processo NCC</th><td>" + escapeHtml(val("NumeroProcesso")) + "</td></tr>";
    html += "<tr><th>Fluig</th><td>" + escapeHtml(val("Fluig")) + "</td></tr>";
    html += "</tbody></table>";
    return html;
  }

  function abrirModalPreview(opts) {
    opts = opts || {};
    var overlay = document.getElementById("modal-preview-overlay");
    var title = document.getElementById("modal-preview-title");
    var btnDocx = document.getElementById("btn-download-docx-ract");
    if (title) title.textContent = opts.title || "Pré-visualização";
    if (btnDocx) {
      btnDocx.style.display = opts.showDocxRact ? "inline-block" : "none";
    }
    overlay.classList.add("ativo");
    overlay.setAttribute("aria-hidden", "false");
  }

  function fecharModalPreview() {
    var overlay = document.getElementById("modal-preview-overlay");
    overlay.classList.remove("ativo");
    overlay.setAttribute("aria-hidden", "true");
    var btnDocx = document.getElementById("btn-download-docx-ract");
    if (btnDocx) btnDocx.style.display = "none";
  }

  function abrirModalRegistro() {
    var overlay = document.getElementById("modal-registro-overlay");
    var header = document.getElementById("registro-header-info");
    var corpo = document.querySelector("#registro-tabela tbody");
    var partes = [];
    var sit = situacoesSelecionadas();
    if (sit.length) partes.push("<strong>Situação da certificação:</strong> " + escapeHtml(sit.join(", ")));
    var fluig = val("Fluig");
    if (fluig) partes.push("<strong>Fluig:</strong> " + escapeHtml(fluig));
    var obs = val("ObservacoesGerais");
    if (obs) partes.push("<strong>Observações:</strong> " + escapeHtml(obs));
    header.innerHTML = partes.join("<br>");
    capturarRegistroAvaliacao();
    var snapshot = REGISTRO_AVALIACAO_CACHE.slice();
    remontarCorpoRegistro(corpo, snapshot);
    overlay.classList.add("ativo");
    overlay.setAttribute("aria-hidden", "false");
  }

  function refrescarTabelaRegistroAvaliacao() {
    var overlay = document.getElementById("modal-registro-overlay");
    if (!overlay || !overlay.classList.contains("ativo")) return;
    var corpo = document.querySelector("#registro-tabela tbody");
    if (!corpo) return;
    capturarRegistroAvaliacao();
    var snapshot = REGISTRO_AVALIACAO_CACHE.slice();
    remontarCorpoRegistro(corpo, snapshot);
  }

  function fecharModalRegistro() {
    var overlay = document.getElementById("modal-registro-overlay");
    overlay.classList.remove("ativo");
    overlay.setAttribute("aria-hidden", "true");
  }

  var TEMPLATE_RACT_URLS = [
    "docs/RACT.docx",
    "templates/RACT.docx",
    "templates/Relat%C3%B3rio%20de%20Avalia%C3%A7%C3%A3o%20da%20Conformidade%20T%C3%A9cnica.docx",
  ];
  async function fetchFirstOk(urls) {
    for (var i = 0; i < urls.length; i++) {
      var res = await fetch(urls[i]);
      if (res.ok) return { res: res, url: urls[i] };
    }
    return null;
  }

  async function gerarDocxRact(opts) {
    opts = opts || {};
    var shouldDownload = opts.download !== false;
    if (!window.JSZip) {
      alert("JSZip não carregou. Verifique a conexão.");
      return;
    }
    var got = await fetchFirstOk(TEMPLATE_RACT_URLS);
    if (!got) {
      alert("Coloque o template RACT em templates/ (ex.: RACT.docx), na mesma pasta servida pelo HTTP.");
      return;
    }
    var buf = await got.res.arrayBuffer();
    var zip = await JSZip.loadAsync(buf);

    /** Substitui em todos os XMLs do Word (document, headers, footers). */
    async function mapWordXmlFiles(replacer) {
      var names = [];
      zip.forEach(function (relativePath, file) {
        if (file.dir) return;
        if (!/^word\/.*\.xml$/i.test(relativePath)) return;
        names.push(relativePath);
      });
      for (var i = 0; i < names.length; i++) {
        var name = names[i];
        var xml = await zip.file(name).async("string");
        var next = replacer(xml, name);
        if (next != null && next !== xml) {
          zip.file(name, next);
        }
      }
    }

    var solicitanteRazao = val("SolicitanteRazaoSocial");
    var solicitanteCnpj = val("SolicitanteCNPJ");
    var solicitanteEndereco = val("SolicitanteEndereco");
    var solicitanteCep = val("SolicitanteCEP");
    var solicitantePais = val("SolicitantePais");
    var fabricanteRazao = val("FabricanteRazaoSocial");
    var fabricanteCnpj = val("FabricanteCNPJ");
    var fabricanteEndereco = val("FabricanteEndereco");
    var fabricanteCep = val("FabricanteCEP");
    var fabricantePais = val("FabricantePais");
    var escopo = val("Escopo");
    var portaria = val("Portaria");
    var normaPrincipal = val("NormaPrincipal");
    var normaSec = val("NormaSecundaria");
    var normas = [normaPrincipal, normaSec].filter(Boolean).join(" / ");
    var familia = val("Familia");
    var marca = val("Marca");
    var tipoProduto = document.querySelector('input[name="tipoProduto"]:checked');
    var modeloProduto = val("ModeloProduto");
    var produtoServico = ["Aquecedor de Água à Gás", tipoProduto ? tipoProduto.value : "", marca]
      .filter(Boolean)
      .join(" ");
    var familiaModeloLinha = [familia ? "Família: " + familia : "", marca ? "Marca: " + marca : "", modeloProduto ? "Modelo: " + modeloProduto : ""]
      .filter(Boolean)
      .join(" | ");

    var situacoes = situacoesSelecionadas();
    var numeroProcesso = val("NumeroProcesso");
    var fluig = val("Fluig");
    var obsGerais = val("ObservacoesGerais");
    var dataAuditoria = val("DataAuditoria");

    var historicoRows = coletarHistoricoAvaliacoes();
    var temHistorico = historicoRows.some(function (r) {
      return r.ref || r.aval || r.data || r.det;
    });

    var registros = capturarRegistroAvaliacao();

    var relatorios = coletarRelatorios();
    var modelos = coletarModelosNomes();
    var nomesModelos = modelos
      .map(function (m) {
        return m.nome;
      })
      .filter(Boolean);

    var solicitanteLinha2 = [solicitanteEndereco, solicitantePais].filter(Boolean).join(", ");
    if (solicitanteCep) solicitanteLinha2 += (solicitanteLinha2 ? ", " : "") + "CEP: " + solicitanteCep;
    var fabricanteLinha2 = [fabricanteEndereco, fabricantePais].filter(Boolean).join(", ");
    if (fabricanteCep) fabricanteLinha2 += (fabricanteLinha2 ? ", " : "") + "CEP: " + fabricanteCep;

    function fillAfterLabel(label, value) {
      return function (xml) {
        if (!value) return xml;
        var re = new RegExp(
          "(<w:t>" +
            label.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") +
            "</w:t>[\\s\\S]*?</w:tc>[\\s\\S]*?<w:tcPr>[\\s\\S]*?</w:tcPr>)<w:p([^>]*)\\/>"
        );
        return xml.replace(re, "$1<w:p$2><w:r><w:t>" + escapeXml(value) + "</w:t></w:r></w:p>");
      };
    }

    function xmlHardTokens(xml) {
      // Tokens do template legado (placeholders com colchetes)
      xml = replaceFirst(xml, "[Razão social]", escapeXml(solicitanteRazao));
      xml = replaceFirst(xml, "[Endereço], [Cidade, UF], [País], CEP: [XXXXX]", escapeXml(solicitanteLinha2));
      xml = replaceFirst(xml, "CNPJ: [XXXXX]", "CNPJ: " + escapeXml(solicitanteCnpj));
      xml = replaceFirst(xml, "[Razão social]", escapeXml(fabricanteRazao));
      xml = replaceFirst(xml, "[Endereço], [Cidade, UF], [País], CEP: [XXXXX]", escapeXml(fabricanteLinha2));
      xml = replaceFirst(xml, "CNPJ: [XXXXX]", "CNPJ: " + escapeXml(fabricanteCnpj));

      // Tokens mais fáceis (se o template tiver no formato {{Campo}} ou [Campo])
      var tokenPairs = {
        "{{SolicitanteRazaoSocial}}": solicitanteRazao,
        "{{SolicitanteEnderecoLinha}}": solicitanteLinha2,
        "{{SolicitanteCNPJ}}": solicitanteCnpj,
        "{{FabricanteRazaoSocial}}": fabricanteRazao,
        "{{FabricanteEnderecoLinha}}": fabricanteLinha2,
        "{{FabricanteCNPJ}}": fabricanteCnpj,
        "{{Escopo}}": escopo,
        "{{Portaria}}": portaria,
        "{{NormasAplicaveis}}": normas,
        "{{ProdutoServico}}": produtoServico,
        "{{Familia}}": familia,
        "{{Marca}}": marca,
        "{{ModeloProduto}}": modeloProduto,
        "{{FamiliaModelo}}": familiaModeloLinha,
        "{{SituacaoCertificacao}}": situacoes.join(", "),
        "{{NumeroProcesso}}": numeroProcesso,
        "{{Fluig}}": fluig,
        "{{DataAuditoria}}": dataAuditoria,
        "{{ObservacoesGerais}}": obsGerais,
        "{{Modelos}}": nomesModelos.join(", "),
      };

      // Variações comuns de placeholder em templates Word.
      tokenPairs["[SolicitanteRazaoSocial]"] = solicitanteRazao;
      tokenPairs["[SolicitanteEndereco]"] = solicitanteEndereco;
      tokenPairs["[SolicitanteEnderecoLinha]"] = solicitanteLinha2;
      tokenPairs["[SolicitanteCEP]"] = solicitanteCep;
      tokenPairs["[SolicitantePais]"] = solicitantePais;
      tokenPairs["[SolicitanteCNPJ]"] = solicitanteCnpj;
      tokenPairs["[FabricanteRazaoSocial]"] = fabricanteRazao;
      tokenPairs["[FabricanteEndereco]"] = fabricanteEndereco;
      tokenPairs["[FabricanteEnderecoLinha]"] = fabricanteLinha2;
      tokenPairs["[FabricanteCEP]"] = fabricanteCep;
      tokenPairs["[FabricantePais]"] = fabricantePais;
      tokenPairs["[FabricanteCNPJ]"] = fabricanteCnpj;
      tokenPairs["[ProdutoServico]"] = produtoServico;
      tokenPairs["[Familia]"] = familia;
      tokenPairs["[Marca]"] = marca;
      tokenPairs["[ModeloProduto]"] = modeloProduto;
      tokenPairs["[FamiliaModelo]"] = familiaModeloLinha;
      tokenPairs["«SolicitanteRazaoSocial»"] = solicitanteRazao;
      tokenPairs["«SolicitanteEnderecoLinha»"] = solicitanteLinha2;
      tokenPairs["«SolicitanteCNPJ»"] = solicitanteCnpj;
      tokenPairs["«FabricanteRazaoSocial»"] = fabricanteRazao;
      tokenPairs["«FabricanteEnderecoLinha»"] = fabricanteLinha2;
      tokenPairs["«FabricanteCNPJ»"] = fabricanteCnpj;
      Object.keys(tokenPairs).forEach(function (k) {
        // Sempre tentar pelo método "robusto" (tokens quebrados em runs)
        xml = replaceTokenInWordXml(xml, k, tokenPairs[k] || "");
      });

      // Preenche células após labels (tabela do template)
      xml = fillAfterLabel("Escopo:", escopo)(xml);
      xml = fillAfterLabel("Portaria:", portaria)(xml);
      xml = fillAfterLabel("Produto/Serviço:", produtoServico)(xml);
      xml = fillAfterLabel("Familia / Modelo:", familiaModeloLinha)(xml);
      xml = fillAfterLabel("Família / Modelo:", familiaModeloLinha)(xml);
      xml = fillAfterLabel("Normas Aplicáveis:", normas)(xml);

      // Preenchimento direto dos blocos de Solicitante/Fabricante por labels.
      xml = fillAfterLabel("Solicitante", solicitanteRazao)(xml);
      xml = fillAfterLabel("Solicitante:", solicitanteRazao)(xml);
      xml = fillAfterLabel("Endereço do solicitante", solicitanteLinha2)(xml);
      xml = fillAfterLabel("Endereço do solicitante:", solicitanteLinha2)(xml);
      xml = fillAfterLabel("CNPJ do solicitante", solicitanteCnpj)(xml);
      xml = fillAfterLabel("CNPJ do solicitante:", solicitanteCnpj)(xml);
      xml = fillAfterLabel("Fabricante", fabricanteRazao)(xml);
      xml = fillAfterLabel("Fabricante:", fabricanteRazao)(xml);
      xml = fillAfterLabel("Endereço do fabricante", fabricanteLinha2)(xml);
      xml = fillAfterLabel("Endereço do fabricante:", fabricanteLinha2)(xml);
      xml = fillAfterLabel("CNPJ do fabricante", fabricanteCnpj)(xml);
      xml = fillAfterLabel("CNPJ do fabricante:", fabricanteCnpj)(xml);

      xml = fillAfterLabel("Situação de certificação", situacoes.join(", "))(xml);
      xml = fillAfterLabel("Situação de certificação:", situacoes.join(", "))(xml);
      xml = fillAfterLabel("Número do processo", numeroProcesso)(xml);
      xml = fillAfterLabel("Número do processo:", numeroProcesso)(xml);
      xml = fillAfterLabel("Fluig", fluig)(xml);
      xml = fillAfterLabel("Fluig:", fluig)(xml);
      xml = fillAfterLabel("Data de auditoria", dataAuditoria)(xml);
      xml = fillAfterLabel("Data de auditoria:", dataAuditoria)(xml);

      // Blocos textuais: registro, histórico, relatórios e observações (quando o template tiver os marcadores)
      if (registros && registros.length) {
        var linhasReg = ["Requisito | Avaliação | Observações"];
        registros.forEach(function (r) {
          linhasReg.push((r.requisito || "") + " | " + (r.avaliacao || "") + " | " + (r.observacoes || ""));
        });
        xml = replaceFirst(
          xml,
          "(Inserir tabelas de avaliação do escopo e modelo de certificação aplicável)",
          escapeXml(linhasReg.join(" \\n"))
        );
        xml = replaceTokenInWordXml(xml, "{{RegistroAvaliacao}}", linhasReg.join(" \n"));
      }

      if (temHistorico) {
        var linhasHist = ["Ref. | Data | Histórico | Detalhes"];
        historicoRows.forEach(function (r) {
          if (r.ref || r.aval || r.data || r.det) {
            linhasHist.push((r.ref || "") + " | " + (r.data || "") + " | " + (r.aval || "") + " | " + (r.det || ""));
          }
        });
        xml = replaceTokenInWordXml(xml, "{{HistoricoAvaliacoes}}", linhasHist.join(" \n"));
        xml = replaceFirst(xml, "(Inserir tabela de avaliações)", escapeXml(linhasHist.join(" \\n")));
      }

      if (relatorios && relatorios.length) {
        var linhasRel = ["Nº | Laboratório | Norma | Data"];
        relatorios.forEach(function (r) {
          if (r.numero || r.laboratorio || r.norma || r.data) {
            linhasRel.push((r.numero || "") + " | " + (r.laboratorio || "") + " | " + (r.norma || "") + " | " + (r.data || ""));
          }
        });
        xml = replaceTokenInWordXml(xml, "{{RelatoriosEnsaio}}", linhasRel.join(" \n"));
      }

      if (obsGerais) {
        xml = replaceTokenInWordXml(xml, "{{ObservacoesGerais}}", obsGerais);
        xml = replaceFirst(xml, "(Inserir observações)", escapeXml(obsGerais));
      }

      // Template RACT atual: campos em tabela sem placeholders explícitos.
      // Preenche a célula de valor (2ª coluna) pela célula de rótulo (1ª coluna).
      xml = applyTableLabelMapping(xml, {
        Solicitante: [solicitanteRazao, solicitanteLinha2, "CEP: " + (solicitanteCep || ""), "CNPJ: " + (solicitanteCnpj || "")]
          .filter(Boolean)
          .join(" | "),
        Fabricante: [fabricanteRazao, fabricanteLinha2, "CEP: " + (fabricanteCep || ""), "CNPJ: " + (fabricanteCnpj || "")]
          .filter(Boolean)
          .join(" | "),
        "Situação de Certificação": situacoes.join(", "),
        "Número do Processo": numeroProcesso,
        Fluig: fluig,
        Escopo: escopo,
        Portaria: portaria,
        "Produto/Serviço": produtoServico,
        "Familia / Modelo": familiaModeloLinha,
        "Família / Modelo": familiaModeloLinha,
        "Normas Aplicáveis": normas,
      });

      // Preenche as tabelas dinâmicas do RACT com linhas reais.
      xml = applyRactDynamicTables(xml, historicoRows, registros, fluig);

      return xml;
    }

    await mapWordXmlFiles(function (xml) {
      return xmlHardTokens(xml);
    });

    var outBlob = await zip.generateAsync({ type: "blob" });
    if (shouldDownload) {
      var a = document.createElement("a");
      a.href = URL.createObjectURL(outBlob);
      a.download = "RACT_preenchido.docx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () {
        URL.revokeObjectURL(a.href);
      }, 2000);
    }
    return outBlob;
  }

  async function renderRactDocxPreview() {
    var preview = document.getElementById("preview-container");
    if (!preview) return;
    preview.innerHTML = "<div class='preview-muted'>Gerando miniatura do RACT preenchido…</div>";

    if (!window.docx || typeof window.docx.renderAsync !== "function") {
      preview.innerHTML = buildPreviewHtml();
      return;
    }

    try {
      var blob = await gerarDocxRact({ download: false });
      if (!blob) {
        preview.innerHTML = "<div class='preview-muted'>Não foi possível gerar a miniatura do documento.</div>";
        return;
      }

      var buffer = await blob.arrayBuffer();
      preview.innerHTML = "";
      await window.docx.renderAsync(buffer, preview, null, {
        inWrapper: true,
        breakPages: true,
        renderHeaders: true,
        renderFooters: true,
        ignoreWidth: false,
        ignoreHeight: false,
      });

      var wrapper = preview.querySelector(".docx-wrapper");
      if (wrapper) {
        wrapper.style.background = "#f2f3f5";
        wrapper.style.padding = "12px";
      }
      var sections = preview.querySelectorAll(".docx");
      sections.forEach(function (sec) {
        sec.style.transformOrigin = "top center";
        sec.style.transform = "scale(0.78)";
        sec.style.margin = "0 auto -180px";
      });
    } catch (err) {
      console.error(err);
      preview.innerHTML =
        "<div class='preview-muted'>Não foi possível renderizar a miniatura do DOCX. Exibindo pré-visualização em HTML.</div>" +
        buildPreviewHtml();
    }
  }

  gerarDocxRactPublic = gerarDocxRact;
  window.gerarDocxRact = function () {
    return gerarDocxRactPublic();
  };

  /** Mesmo valor em Certificado e Confirmação (só o campo com name é enviado / lido por val()). */
  function initDataAuditoriaEspelho() {
    var primary = document.getElementById("DataAuditoria");
    var espelho = document.getElementById("DataAuditoriaConfirmacao");
    if (!primary || !espelho) return;
    espelho.value = primary.value;
    function paraPrimary() {
      primary.value = espelho.value;
    }
    function paraEspelho() {
      espelho.value = primary.value;
    }
    primary.addEventListener("input", paraEspelho);
    primary.addEventListener("change", paraEspelho);
    espelho.addEventListener("input", paraPrimary);
    espelho.addEventListener("change", paraPrimary);
  }

  function initFormTabs() {
    var sect = document.getElementById("sect-ract");
    if (!sect) return;
    sect.querySelectorAll(".form-tab").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var id = btn.getAttribute("data-form-tab");
        if (!id) return;
        sect.querySelectorAll(".form-tab").forEach(function (b) {
          b.classList.toggle("active", b === btn);
        });
        sect.querySelectorAll(".form-panel").forEach(function (p) {
          p.classList.toggle("active", p.id === "form-panel-" + id);
        });
      });
    });
  }

  /** Atalhos do menu lateral (welcome-entry.js) — ativa a aba do formulário RACT. */
  window.ractAtivarFormTab = function (tabId) {
    if (!tabId) return;
    var sect = document.getElementById("sect-ract");
    if (!sect) return;
    var btn = sect.querySelector('.form-tab[data-form-tab="' + tabId + '"]');
    if (btn) btn.click();
  };

  function init() {
    form = document.getElementById("form-engenharia");
    initFormTabs();
    initDataAuditoriaEspelho();

    var detCb = document.getElementById("ract-detentor-check");
    if (detCb) {
      detCb.addEventListener("change", syncDetentorSecao);
      syncDetentorSecao();
    }

    var addRel = document.getElementById("btn-add-relatorio");
    if (addRel) addRel.addEventListener("click", function () {
      addRelatorioEnsaio();
    });
    var addMod = document.getElementById("btn-add-modelo-ract");
    if (addMod) addMod.addEventListener("click", function () {
      addModeloRact();
    });

    if (document.getElementById("modelos-ract") && !document.querySelector("#modelos-ract .modelo-item")) {
      addModeloRact();
    }

    var addHistBtn = document.getElementById("btn-add-historico");
    if (addHistBtn) {
      addHistBtn.addEventListener("click", function () {
        addHistoricoAvaliacao();
      });
    }
    var hAval = document.getElementById("historico-avaliacoes");
    if (hAval && !hAval.querySelector(".historico-item")) {
      addHistoricoAvaliacao();
      addHistoricoAvaliacao();
    }

    document.querySelectorAll("input[name='situacaoCert']").forEach(function (el) {
      el.addEventListener("change", refrescarTabelaRegistroAvaliacao);
    });

    var prev = document.getElementById("btn-previsualizacao-ract");
    if (prev) {
      prev.addEventListener("click", function () {
        abrirModalPreview({ title: "Pré-visualização (RACT)", showDocxRact: true });
        renderRactDocxPreview().catch(function (err) {
          console.error(err);
          var c = document.getElementById("preview-container");
          if (c) c.innerHTML = buildPreviewHtml();
        });
      });
    }

    var fechar = document.getElementById("btn-fechar-modal");
    if (fechar) fechar.addEventListener("click", fecharModalPreview);
    var overlayPrev = document.getElementById("modal-preview-overlay");
    if (overlayPrev) {
      overlayPrev.addEventListener("click", function (e) {
        if (e.target === overlayPrev) fecharModalPreview();
      });
    }

    var btnDl = document.getElementById("btn-download-docx-ract");
    if (btnDl) {
      btnDl.addEventListener("click", function () {
        gerarDocxRact().catch(function (err) {
          console.error(err);
          alert("Erro ao gerar DOCX. Veja o console.");
        });
      });
    }

    var btnPvCert = document.getElementById("btn-previsualizacao-cert");
    if (btnPvCert) {
      btnPvCert.addEventListener("click", function () {
        document.getElementById("preview-container").innerHTML = buildCertPreviewHtml();
        abrirModalPreview({ title: "Pré-visualização (certificado)", showDocxRact: false });
      });
    }

    var btnPvConf = document.getElementById("btn-previsualizacao-conf");
    if (btnPvConf) {
      btnPvConf.addEventListener("click", function () {
        document.getElementById("preview-container").innerHTML = buildConfPreviewHtml();
        abrirModalPreview({ title: "Pré-visualização (confirmação)", showDocxRact: false });
      });
    }

    var btnReg = document.getElementById("btn-registro-avaliacao");
    if (btnReg) btnReg.addEventListener("click", abrirModalRegistro);
    var btnFechReg = document.getElementById("btn-fechar-registro");
    if (btnFechReg) btnFechReg.addEventListener("click", fecharModalRegistro);
    var overlayReg = document.getElementById("modal-registro-overlay");
    if (overlayReg) {
      overlayReg.addEventListener("click", function (e) {
        if (e.target === overlayReg) fecharModalRegistro();
      });
    }
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();

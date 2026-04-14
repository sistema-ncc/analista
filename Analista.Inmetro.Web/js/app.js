import saveAs from "file-saver";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  AlignmentType,
  ImageRun,
} from "docx";

const form = document.getElementById("form-engenharia");
const modelosHost = document.getElementById("modelos-ract");
const statusMsg = document.getElementById("status-msg");
const qrFileInput = document.getElementById("qr-file");

function setStatus(text, type) {
  if (!statusMsg) return;
  statusMsg.textContent = text;
  statusMsg.className = "status" + (type ? ` ${type}` : "");
}

function cnpjValido(cnpj) {
  const pattern = /^\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}$|^\d{14}$/;
  return pattern.test(String(cnpj).trim());
}

function collectForm() {
  const fd = new FormData(form);
  const detCb = form.querySelector('[name="IsDetentorTecnologia"]');
  const isDet = detCb ? detCb.checked : false;
  const fabRadio = form.querySelector('input[name="fabricanteLocalTipo"]:checked');
  const tipoProd = form.querySelector('input[name="tipoProduto"]:checked');
  const detLoc = form.querySelector('input[name="detentorLocalTipo"]:checked');

  const modelosList = fd.getAll("Modelos[]").map((s) => String(s).trim()).filter(Boolean);
  const modeloPrincipal = modelosList.length ? modelosList[0] : "";
  const modeloProduto = String(fd.get("ModeloProduto") ?? "").trim();

  const produtoTipo = tipoProd ? tipoProd.value : "Instantâneo";
  const produtoTexto = "Aquecedor de Água à Gás " + produtoTipo;

  return {
    SolicitanteRazaoSocial: String(fd.get("SolicitanteRazaoSocial") ?? "").trim(),
    SolicitanteEndereco: String(fd.get("SolicitanteEndereco") ?? "").trim(),
    SolicitantePais: String(fd.get("SolicitantePais") ?? "").trim(),
    SolicitanteCEP: String(fd.get("SolicitanteCEP") ?? "").trim(),
    SolicitanteCNPJ: String(fd.get("SolicitanteCNPJ") ?? "").trim(),
    FabricanteLocal: fabRadio ? String(fabRadio.value).trim() : "",
    FabricanteRazaoSocial: String(fd.get("FabricanteRazaoSocial") ?? "").trim(),
    FabricanteEndereco: String(fd.get("FabricanteEndereco") ?? "").trim(),
    FabricantePais: String(fd.get("FabricantePais") ?? "").trim(),
    FabricanteCEP: String(fd.get("FabricanteCEP") ?? "").trim(),
    FabricanteCNPJ: String(fd.get("FabricanteCNPJ") ?? "").trim(),
    IsDetentorTecnologia: isDet,
    DetentorTecnologiaLocal: isDet && detLoc ? String(detLoc.value).trim() : "",
    DetentorTecnologiaRazaoSocial: String(fd.get("DetentorTecnologiaRazaoSocial") ?? "").trim(),
    DetentorTecnologiaEndereco: String(fd.get("DetentorTecnologiaEndereco") ?? "").trim(),
    DetentorTecnologiaPais: String(fd.get("DetentorTecnologiaPais") ?? "").trim(),
    DetentorTecnologiaCEP: String(fd.get("DetentorTecnologiaCEP") ?? "").trim(),
    DetentorTecnologiaCNPJ: String(fd.get("DetentorTecnologiaCNPJ") ?? "").trim(),
    Escopo: String(fd.get("Escopo") ?? "").trim(),
    Portaria: String(fd.get("Portaria") ?? "").trim(),
    Produto: produtoTexto,
    Marca: String(fd.get("Marca") ?? "").trim(),
    Familia: String(fd.get("Familia") ?? "").trim(),
    ModeloProduto: modeloProduto,
    Modelo: modeloProduto || modeloPrincipal,
    Modelos: modelosList,
    NormaPrincipal: String(fd.get("NormaPrincipal") ?? "").trim(),
    NormaSecundaria: String(fd.get("NormaSecundaria") ?? "").trim(),
    NumeroProcesso: String(fd.get("NumeroProcesso") ?? "").trim(),
    Fluig: String(fd.get("Fluig") ?? "").trim(),
  };
}

/**
 * Espelha InmetroService.ValidaFormulario — retorna nome do campo ou "true".
 * @param {ReturnType<typeof collectForm>} data
 */
function validaFormulario(data) {
  if (!data.SolicitanteRazaoSocial) return "SolicitanteRazaoSocial";
  if (!data.SolicitanteEndereco) return "SolicitanteEndereco";
  if (!data.SolicitantePais) return "SolicitantePais";
  if (!data.SolicitanteCEP) return "SolicitanteCEP";
  if (!data.SolicitanteCNPJ) return "SolicitanteCNPJ";
  if (!data.FabricanteLocal) return "FabricanteLocal";
  if (!data.FabricanteRazaoSocial) return "FabricanteRazaoSocial";
  if (!data.FabricanteEndereco) return "FabricanteEndereco";
  if (!data.FabricantePais) return "FabricantePais";
  if (data.IsDetentorTecnologia) {
    if (!data.DetentorTecnologiaRazaoSocial) return "DetentorTecnologiaRazaoSocial";
    if (!data.DetentorTecnologiaEndereco) return "DetentorTecnologiaEndereco";
    if (!data.DetentorTecnologiaPais) return "DetentorTecnologiaPais";
  }
  if (!data.Escopo) return "Escopo";
  if (!data.Portaria) return "Portaria";
  if (!data.Produto) return "Produto";
  if (!data.Marca) return "Marca";
  if (!data.Familia) return "Familia";
  if (!data.Modelo) return "ModeloProduto";
  if (!data.NormaPrincipal) return "NormaPrincipal";
  if (!data.NormaSecundaria) return "NormaSecundaria";
  if (!data.NumeroProcesso) return "NumeroProcesso";
  if (!data.Fluig) return "Fluig";
  return "true";
}

function clearFieldErrors() {
  form.querySelectorAll(".field-error").forEach((el) => el.classList.remove("field-error"));
  if (modelosHost) modelosHost.classList.remove("field-error");
}

function highlightField(name) {
  if (name === "Modelos") {
    if (modelosHost) modelosHost.classList.add("field-error");
    return;
  }
  const el = form.querySelector(`[name="${name}"]`);
  if (el) el.classList.add("field-error");
}

function p(text, opts = {}) {
  return new Paragraph({
    alignment: opts.align,
    spacing: opts.spacing,
    children: [
      new TextRun({
        text,
        bold: opts.bold,
        italics: opts.italics,
        size: opts.size ? opts.size * 2 : undefined,
      }),
    ],
  });
}

const tableBorders = {
  top: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
  bottom: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
  left: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
  right: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
  insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
  insideVertical: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
};

function cell(children, widthPct) {
  return new TableCell({
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    children: children.map((c) => (typeof c === "string" ? p(c) : c)),
  });
}

function rowTwoCol(label, valueBold, valueLines) {
  const lines = valueLines ?? [];
  const cells = [
    cell([p(label, { size: 9 })], 22),
    cell(
      [
        p(valueBold, { bold: true, size: 10 }),
        ...lines.map((t) => p(t, { size: 10 })),
      ],
      78
    ),
  ];
  return new TableRow({ children: cells });
}

function fabricanteEnderecoLinha(m) {
  return `${m.FabricanteEndereco}${m.FabricanteCEP || ""}, ${m.FabricantePais}`;
}

function detentorEnderecoLinha(m) {
  const cep = m.DetentorTecnologiaCEP ? m.DetentorTecnologiaCEP : "";
  return `${m.DetentorTecnologiaEndereco}${cep}${m.DetentorTecnologiaPais ? ", " + m.DetentorTecnologiaPais : ""}`;
}

/**
 * @param {ReturnType<typeof collectForm>} m
 * @param {ArrayBuffer | null} qrBuffer
 * @param {"png"|"jpg"|"gif"|"bmp"} [qrType]
 */
function buildCertificadoDoc(m, qrBuffer, qrType = "png") {
  const children = [
    p("Certificado de Conformidade Técnica (CCT)", { bold: true, size: 14, align: AlignmentType.CENTER }),
    p(" ", { size: 8 }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        rowTwoCol("Solicitante", m.SolicitanteRazaoSocial, [
          `${m.SolicitanteEndereco}, ${m.SolicitanteCEP}, ${m.SolicitantePais}`,
          m.SolicitanteCNPJ,
        ]),
        rowTwoCol("Fabricante", m.FabricanteRazaoSocial, [
          fabricanteEnderecoLinha(m),
          m.FabricanteCNPJ || " ",
        ]),
      ],
    }),
  ];

  if (m.IsDetentorTecnologia) {
    children.push(p(" ", { size: 6 }));
    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: tableBorders,
        rows: [
          rowTwoCol("Detentor da tecnologia", m.DetentorTecnologiaRazaoSocial, [
            detentorEnderecoLinha(m),
            m.DetentorTecnologiaCNPJ || "",
          ]),
        ],
      })
    );
  }

  children.push(p(" ", { size: 8 }));
  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        rowTwoCol("Produto", m.Produto, []),
        rowTwoCol("Família", m.Familia, []),
        rowTwoCol("Modelo (ref.)", m.Modelo, []),
        rowTwoCol("Marca", m.Marca, []),
        rowTwoCol("Fluig", m.Fluig, []),
      ],
    })
  );

  const modeloRows = m.Modelos.map(
    (mod) =>
      new TableRow({
        children: [
          cell([p(mod, { size: 10 })], 50),
          cell([p(m.Marca, { size: 10 })], 50),
        ],
      })
  );
  children.push(p("Modelos certificados", { bold: true, size: 11 }));
  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        new TableRow({
          children: [cell([p("Modelo", { bold: true })], 50), cell([p("Marca", { bold: true })], 50)],
        }),
        ...modeloRows,
      ],
    })
  );

  if (qrBuffer && qrBuffer.byteLength > 0) {
    children.push(p(" ", { size: 8 }));
    children.push(
      new Paragraph({
        children: [
          new ImageRun({
            data: qrBuffer,
            transformation: { width: 120, height: 120 },
            type: qrType,
          }),
        ],
      })
    );
  }

  return new Document({
    sections: [{ properties: {}, children }],
  });
}

/** @param {ReturnType<typeof collectForm>} m */
function buildRactDoc(m) {
  const children = [
    p("Relatório de Avaliação da Conformidade Técnica - RACT", {
      bold: true,
      size: 14,
      align: AlignmentType.CENTER,
    }),
    p(" ", { size: 6 }),
    p("Informações gerais do solicitante / fabricante", { bold: true, size: 11 }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        rowTwoCol("Solicitante", m.SolicitanteRazaoSocial, [
          `${m.SolicitanteEndereco}, ${m.SolicitantePais}`,
          `CEP: ${m.SolicitanteCEP}, CNPJ: ${m.SolicitanteCNPJ}`,
        ]),
        rowTwoCol("Fabricante", m.FabricanteRazaoSocial, [
          `${m.FabricanteEndereco}, ${m.FabricantePais}${m.FabricanteCEP ? ", CEP: " + m.FabricanteCEP : ""}`,
          m.FabricanteCNPJ ? `CNPJ: ${m.FabricanteCNPJ}` : " ",
        ]),
      ],
    }),
    p(" ", { size: 8 }),
    p("Escopo e produto", { bold: true, size: 11 }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        rowTwoCol("Escopo", m.Escopo, []),
        rowTwoCol("Portaria", m.Portaria, []),
        rowTwoCol("Produto", m.Produto, []),
        rowTwoCol("Família", m.Familia, []),
        rowTwoCol("Marca", m.Marca, []),
        rowTwoCol("Modelo", m.Modelo, []),
        rowTwoCol("Normas aplicáveis", `${m.NormaPrincipal}${m.NormaSecundaria ? " / " + m.NormaSecundaria : ""}`, []),
        rowTwoCol("Número do processo (NCC)", m.NumeroProcesso, []),
      ],
    }),
    p(" ", { size: 8 }),
    p(
      "Textos legais e dispositivos adicionais seguem o modelo oficial INMETRO utilizado no sistema original (blocos extensos de avaliação e decisão). Este arquivo contém todos os campos dinâmicos equivalentes ao RACT gerado em C#.",
      { size: 9, italics: true }
    ),
  ];

  return new Document({
    sections: [{ properties: {}, children }],
  });
}

/** @param {ReturnType<typeof collectForm>} m */
function buildConfirmacaoDoc(m) {
  const children = [
    p("Confirmação de conformidade", { bold: true, size: 14, align: AlignmentType.CENTER }),
    p(" ", { size: 8 }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        rowTwoCol("Solicitante", m.SolicitanteRazaoSocial, [
          `${m.SolicitanteEndereco}, ${m.SolicitanteCEP}, ${m.SolicitantePais}`,
          m.SolicitanteCNPJ,
        ]),
        rowTwoCol("Processo NCC", m.NumeroProcesso, []),
        rowTwoCol("Fluig", m.Fluig, []),
        rowTwoCol("Portaria", m.Portaria, []),
        rowTwoCol("Fabricante", m.FabricanteRazaoSocial, [
          `${m.FabricanteEndereco}${m.FabricanteCEP ? m.FabricanteCEP : ""}, ${m.FabricantePais}`,
          m.FabricanteCNPJ || " ",
        ]),
        rowTwoCol("Produto", m.Produto, []),
        rowTwoCol("Marca", m.Marca, []),
        rowTwoCol("Família", m.Familia, []),
        rowTwoCol("Modelo", m.Modelo, []),
        rowTwoCol("Normas", `${m.NormaPrincipal}${m.NormaSecundaria ? " — " + m.NormaSecundaria : ""}`, []),
      ],
    }),
    p(
      "Demais tabelas e cláusulas do documento de confirmação oficial podem ser acrescentadas conforme o template Word do sistema C#.",
      { size: 9, italics: true }
    ),
  ];

  return new Document({
    sections: [{ properties: {}, children }],
  });
}

async function readQrPayload() {
  const f = qrFileInput?.files?.[0];
  if (!f) return { buffer: null, type: /** @type {const} */ ("png") };
  const buffer = await f.arrayBuffer();
  const type = guessImageType(f);
  return { buffer, type };
}

function guessImageType(file) {
  const n = file.name.toLowerCase();
  if (n.endsWith(".png")) return "png";
  if (n.endsWith(".jpg") || n.endsWith(".jpeg")) return "jpg";
  if (n.endsWith(".gif")) return "gif";
  if (n.endsWith(".bmp")) return "bmp";
  return "png";
}

function runValidation(showOk = true) {
  clearFieldErrors();
  const data = collectForm();
  const r = validaFormulario(data);
  if (r !== "true") {
    highlightField(r);
    setStatus(`Preencha o campo indicado: ${r}.`, "err");
    return null;
  }
  if (!cnpjValido(data.SolicitanteCNPJ)) {
    highlightField("SolicitanteCNPJ");
    setStatus("CNPJ do solicitante: use o formato 00.000.000/0001-00 ou 14 dígitos.", "err");
    return null;
  }
  if (data.FabricanteCNPJ && !cnpjValido(data.FabricanteCNPJ)) {
    highlightField("FabricanteCNPJ");
    setStatus("CNPJ do fabricante inválido.", "err");
    return null;
  }
  if (
    data.IsDetentorTecnologia &&
    data.DetentorTecnologiaCNPJ &&
    !cnpjValido(data.DetentorTecnologiaCNPJ)
  ) {
    highlightField("DetentorTecnologiaCNPJ");
    setStatus("CNPJ do detentor da tecnologia inválido.", "err");
    return null;
  }
  if (showOk) setStatus("Formulário válido.", "ok");
  return data;
}

async function downloadDoc(buildFn, filename) {
  setStatus("Gerando documento…", "");
  const doc = buildFn();
  const blob = await Packer.toBlob(doc);
  saveAs(blob, filename);
  setStatus(`Arquivo salvo: ${filename}`, "ok");
}

document.getElementById("btn-certificado").addEventListener("click", async () => {
  const data = runValidation(false);
  if (!data) return;
  const { buffer, type } = await readQrPayload();
  try {
    await downloadDoc(() => buildCertificadoDoc(data, buffer, type), "Certificado-CCT.docx");
  } catch (e) {
    console.error(e);
    try {
      setStatus("Tentando novamente sem imagem QR…", "");
      await downloadDoc(() => buildCertificadoDoc(data, null), "Certificado-CCT.docx");
    } catch (e2) {
      console.error(e2);
      setStatus("Erro ao gerar .docx. Abra a pasta com um servidor HTTP local (ex.: npx serve).", "err");
    }
  }
});

document.getElementById("btn-ract").addEventListener("click", async () => {
  const templateDownloader = window.gerarDocxRact;
  try {
    if (typeof templateDownloader === "function") {
      setStatus("Gerando RACT a partir do template…", "");
      await templateDownloader();
      setStatus("Arquivo salvo: RACT_preenchido.docx", "ok");
    } else {
      const data = runValidation(false);
      if (!data) return;
      await downloadDoc(() => buildRactDoc(data), "RACT.docx");
    }
  } catch (e) {
    console.error(e);
    setStatus("Erro ao gerar RACT. Use um servidor HTTP local se estiver abrindo como arquivo.", "err");
  }
});

document.getElementById("btn-confirmacao").addEventListener("click", async () => {
  const data = runValidation(false);
  if (!data) return;
  try {
    await downloadDoc(() => buildConfirmacaoDoc(data), "Confirmacao.docx");
  } catch (e) {
    console.error(e);
    setStatus("Erro ao gerar confirmação. Use um servidor HTTP local se estiver abrindo como arquivo.", "err");
  }
});
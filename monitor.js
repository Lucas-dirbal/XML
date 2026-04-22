const http = require("http");
const { spawn } = require("child_process");
const dns = require("dns");
const fs = require("fs");
const path = require("path");
const os = require("os");

const BASE_DIR = __dirname;
const PROCESS_DIR = path.join(BASE_DIR, "processo");
const STATUS_FILE = path.join(PROCESS_DIR, "monitor_data", "status.json");
const BACKUP_MONTH_FILE = path.join(PROCESS_DIR, "monitor_data", "backup_mes_status.json");
const XML_SCRIPT = path.join(PROCESS_DIR, "XML.py");
const BACKUP_SCRIPT = path.join(BASE_DIR, "baixar_backups.py");
const BACKUP_COMPANIES_SCRIPT = path.join(PROCESS_DIR, "listar_empresas_backup_monitor.py");
const BACKUP_MANUAL_REGISTER_SCRIPT = path.join(PROCESS_DIR, "registrar_envio_manual_monitor.py");
const DELIVERY_CONTROL_SCRIPT = path.join(PROCESS_DIR, "listar_controle_envios_monitor.py");
const ACCOUNTING_EMAIL_TEST_SCRIPT = path.join(PROCESS_DIR, "enviar_contabilidade_teste_monitor.py");
const ACCOUNTING_EMAIL_TEST_FILE = path.join(
  PROCESS_DIR,
  "monitor_data",
  "email_contabilidade_teste_status.json",
);
const INTERNAL_DELIVERY_CONTROL_DB = path.join(PROCESS_DIR, "monitor_data", "controle_envios_xml.db");
const ACCOUNTING_SELECTED_BACKUPS_ENV = "ACCOUNTING_SELECTED_BACKUPS_JSON";
const XML_TEMP_DIR_ENV = "XML_TEMP_DIR";
const TEMP_BD_DIR = path.join(PROCESS_DIR, "tempBD");
const BACKUP_DATABASE_PATH =
  process.env.GERENCIADOR_FDB_PATH || "\\\\suporte7\\Gerenciador de XML\\Bd\\BD_GERENCIADOR.FDB";
const ACCOUNTING_DESTINATION_LABEL = "Contador de cada empresa";
const HOST = process.env.MONITOR_HOST || "0.0.0.0";
const PUBLIC_HOST = process.env.MONITOR_PUBLIC_HOST || "";
const DEFAULT_PORT = 1101;
const PORT = Number.parseInt(process.env.MONITOR_PORT || `${DEFAULT_PORT}`, 10);
const PYTHON_CMD = process.env.PYTHON_CMD || "python";
let accountingEmailTestRunning = false;
let automaticBackupFlow = {
  active: false,
  selectedCodes: [],
};

function normalizarAccountingSelectedBackups(selectedBackups) {
  const origem = Array.isArray(selectedBackups)
    ? selectedBackups
    : String(selectedBackups || "").split(/[;,]+/);
  const normalized = [];
  const seen = new Set();

  for (const item of origem) {
    const backup = String(item || "").trim();
    if (!backup || seen.has(backup)) {
      continue;
    }
    seen.add(backup);
    normalized.push(backup);
  }

  return normalized;
}

function normalizarCodigoEmpresaFluxo(valor) {
  const digits = String(valor || "").replace(/\D/g, "");
  if (!digits) {
    return "";
  }

  const numero = Number.parseInt(digits, 10);
  if (Number.isNaN(numero)) {
    return digits;
  }

  return String(numero);
}

function extrairCodigoEmpresaDoBackup(backup) {
  const stem = String(backup || "").trim().replace(/\.[^.]+$/, "");
  if (!stem) {
    return "";
  }
  return normalizarCodigoEmpresaFluxo(stem.split("_", 1)[0]);
}

function extrairCodigoEmpresaStatus(item = {}) {
  const codigoResumo = normalizarCodigoEmpresaFluxo(item.codigo_empresa || item.codigo || "");
  if (codigoResumo) {
    return codigoResumo;
  }
  return extrairCodigoEmpresaDoBackup(item.backup || "");
}

function definirFluxoAutomaticoBackups(selectedCodes = []) {
  const codigos = Array.isArray(selectedCodes)
    ? selectedCodes.map((item) => normalizarCodigoEmpresaFluxo(item)).filter(Boolean)
    : [];

  automaticBackupFlow = {
    active: codigos.length > 0,
    selectedCodes: [...new Set(codigos)],
  };
}

function limparFluxoAutomaticoBackups() {
  automaticBackupFlow = {
    active: false,
    selectedCodes: [],
  };
}

function resolverBackupsLiberadosFluxoAutomatico(selectedCodes = []) {
  const codigos = Array.isArray(selectedCodes)
    ? selectedCodes.map((item) => normalizarCodigoEmpresaFluxo(item)).filter(Boolean)
    : [];
  if (!codigos.length) {
    return [];
  }

  const codigosSelecionados = new Set(codigos);
  const statusAtual = loadStatus();
  const bases = Array.isArray(statusAtual.bases) ? statusAtual.bases : [];
  const backups = [];
  const vistos = new Set();

  for (const item of bases) {
    const backup = String(item?.backup || "").trim();
    const email = String(item?.email_contador || "").trim();
    const codigoEmpresa = extrairCodigoEmpresaStatus(item);
    const liberada = String(item?.acao_recomendada || "").trim() === "Pode seguir com o envio do XML";

    if (!backup || !email || !codigoEmpresa || !liberada || !codigosSelecionados.has(codigoEmpresa)) {
      continue;
    }

    if (vistos.has(backup)) {
      continue;
    }

    vistos.add(backup);
    backups.push(backup);
  }

  return backups;
}

async function iniciarEnvioAutomaticoContabilidade(selectedCodes = []) {
  const backupsSelecionados = resolverBackupsLiberadosFluxoAutomatico(selectedCodes);

  if (!backupsSelecionados.length) {
    sobrescreverMensagemBackupMes(
      "Download e processamento concluidos, mas nenhuma empresa selecionada ficou liberada para envio automatico ao contador.",
      "concluido",
    );
    limparFluxoAutomaticoBackups();
    return;
  }

  sobrescreverMensagemBackupMes(
    `Processamento concluido. Iniciando o envio automatico para ${backupsSelecionados.length} empresa(s) selecionada(s).`,
    "concluido",
  );

  try {
    const result = await startAccountingEmailTest({
      selected_backups: backupsSelecionados,
    });

    if (result.ok) {
      sobrescreverMensagemBackupMes(
        `Fluxo automatico concluido: ${result.message}`,
        "concluido",
      );
      return;
    }

    sobrescreverMensagemBackupMes(
      `Processamento concluido, mas o envio automatico para a contabilidade falhou: ${result.message}`,
      "concluido",
    );
  } catch (error) {
    sobrescreverMensagemBackupMes(
      `Processamento concluido, mas o envio automatico para a contabilidade falhou: ${error.message || error}`,
      "concluido",
    );
  } finally {
    limparFluxoAutomaticoBackups();
  }
}

function createProcessState() {
  return {
    running: false,
    pid: null,
    started_at: "",
    finished_at: "",
    exit_code: null,
    error: "",
    stop_requested: false,
  };
}

const xmlProcess = {
  label: "processamento",
  scriptPath: XML_SCRIPT,
  child: null,
  state: createProcessState(),
};

const backupProcess = {
  label: "verificacao de backup do mes",
  scriptPath: BACKUP_SCRIPT,
  child: null,
  state: createProcessState(),
};

function resetManagedProcess(managedProcess) {
  managedProcess.state.running = false;
  managedProcess.state.pid = null;
  managedProcess.state.started_at = "";
  managedProcess.state.finished_at = "";
  managedProcess.state.exit_code = null;
  managedProcess.state.error = "";
  managedProcess.state.stop_requested = false;
  managedProcess.child = null;
}

resetManagedProcess(xmlProcess);
resetManagedProcess(backupProcess);

function localIp() {
  if (PUBLIC_HOST) {
    return PUBLIC_HOST;
  }
  if (HOST && HOST !== "0.0.0.0" && HOST !== "::") {
    return HOST;
  }
  const interfaces = os.networkInterfaces();
  const candidates = [];

  for (const entries of Object.values(interfaces)) {
    for (const entry of entries || []) {
      if (entry.family !== "IPv4" || entry.internal) {
        continue;
      }
      candidates.push(entry.address);
    }
  }

  const privateCandidates = candidates.filter((address) => {
    if (address.startsWith("192.168.")) {
      return true;
    }
    if (address.startsWith("10.")) {
      return true;
    }
    const octets = address.split(".").map((item) => Number.parseInt(item, 10));
    return octets.length === 4 && octets[0] === 172 && octets[1] >= 16 && octets[1] <= 31;
  });

  const orderedPrivateCandidates = [
    ...privateCandidates.filter((address) => address.startsWith("192.168.")),
    ...privateCandidates.filter((address) => address.startsWith("10.")),
    ...privateCandidates.filter(
      (address) => !address.startsWith("192.168.") && !address.startsWith("10.")
    ),
  ];

  if (orderedPrivateCandidates.length) {
    return orderedPrivateCandidates[0];
  }
  if (candidates.length) {
    return candidates[0];
  }
  return "127.0.0.1";
}

function normalizarIpRemoto(address) {
  const texto = String(address || "").trim();
  if (!texto) {
    return "";
  }
  if (texto === "::1") {
    return "127.0.0.1";
  }
  if (texto.startsWith("::ffff:")) {
    return texto.slice(7);
  }
  return texto;
}

async function resolverNomeMaquinaPorIp(remoteIp) {
  const ip = normalizarIpRemoto(remoteIp);
  if (!ip) {
    return "";
  }
  if (ip === "127.0.0.1") {
    return os.hostname();
  }

  if (dns.promises?.lookupService) {
    try {
      const resultado = await dns.promises.lookupService(ip, 0);
      const hostname = String(resultado?.hostname || "").trim();
      if (hostname && hostname !== ip) {
        return hostname;
      }
    } catch {
      // Se nao houver resolucao reversa disponivel, usamos fallback abaixo.
    }
  }

  if (dns.promises?.reverse) {
    try {
      const nomes = await dns.promises.reverse(ip);
      const hostname = String(Array.isArray(nomes) ? nomes[0] || "" : "").trim();
      if (hostname && hostname !== ip) {
        return hostname;
      }
    } catch {
      // Mantemos fallback para o IP quando o hostname nao puder ser resolvido.
    }
  }

  return "";
}

async function resolverResponsavelBaixaManual(request) {
  const remoteIp = normalizarIpRemoto(request?.socket?.remoteAddress || "");
  const machineName = await resolverNomeMaquinaPorIp(remoteIp);
  const userAgent = String(request?.headers?.["user-agent"] || "").trim();
  return {
    identifier: machineName || remoteIp || "desconhecido",
    machine_name: machineName,
    ip: remoteIp,
    user_agent: userAgent,
  };
}

function statusVazio() {
  return {
    status_execucao: "aguardando",
    mensagem: "Aguardando a primeira execucao do XML.py",
    iniciado_em: "",
    atualizado_em: "",
    finalizado_em: "",
    periodo: { inicio: "", fim: "" },
    progresso: { atual: 0, total: 0, percentual: 0, status: "Sem atividade" },
    resumo_geral: {
      bases_encontradas: 0,
      bases_processadas: 0,
      bases_aptas_envio: 0,
      bases_bloqueadas: 0,
      bases_sem_email: 0,
    },
    arquivos: { relatorio_txt: "", relatorio_xlsx: "" },
    bases: [],
    detalhes_bloqueios: [],
    resultados: [],
    envios: [],
  };
}

function backupMesVazio() {
  return {
    status_execucao: "aguardando",
    mensagem: "Nenhuma verificacao de backup do mes foi executada ainda.",
    atualizado_em: "",
    planilha: "",
    total_planilha: 0,
    total_com_backup_mes: 0,
    total_sem_backup_mes: 0,
    empresas_com_backup_mes: [],
    empresas_sem_backup_mes: [],
    falhas: [],
    progresso: {
      atual: 0,
      total: 0,
      percentual: 0,
      status: "Aguardando inicio da verificacao.",
    },
  };
}

function accountingEmailTestVazio() {
  return {
    status_execucao: "aguardando",
    mensagem: "Nenhum envio para a contabilidade foi executado ainda.",
    iniciado_em: "",
    atualizado_em: "",
    finalizado_em: "",
    destinatario: ACCOUNTING_DESTINATION_LABEL,
    smtp_configurado: "NAO",
    backup: "",
    codigo_empresa: "",
    nome_empresa: "",
    email_contador: "",
    periodo_inicio: "",
    periodo_fim_inclusivo: "",
    status_envio: "",
    documentos_configurados: "",
    quantidade_xml_nfe: "0",
    quantidade_xml_nfce: "0",
    quantidade_xml_cte: "0",
    quantidade_xml_nf_entrada: "0",
    zip: "",
    pdf: "",
    pasta_pacote: "",
    pasta_nfe: "",
    pasta_nfce: "",
    pasta_cte: "",
    pasta_nf_entrada: "",
    total_empresas_selecionadas: 0,
    total_envios_enviados: 0,
    total_envios_sem_disparo: 0,
    total_envios_com_falha: 0,
    total_envios_mes_atual: 0,
    envios_lote: [],
  };
}

function loadStatus() {
  try {
    if (!fs.existsSync(STATUS_FILE)) {
      return statusVazio();
    }
    return JSON.parse(fs.readFileSync(STATUS_FILE, "utf8"));
  } catch {
    return statusVazio();
  }
}

function loadBackupMesStatus() {
  try {
    if (!fs.existsSync(BACKUP_MONTH_FILE)) {
      return backupMesVazio();
    }
    return JSON.parse(fs.readFileSync(BACKUP_MONTH_FILE, "utf8"));
  } catch {
    return backupMesVazio();
  }
}

function loadAccountingEmailTestStatus() {
  try {
    if (!fs.existsSync(ACCOUNTING_EMAIL_TEST_FILE)) {
      return accountingEmailTestVazio();
    }
    return JSON.parse(fs.readFileSync(ACCOUNTING_EMAIL_TEST_FILE, "utf8"));
  } catch {
    return accountingEmailTestVazio();
  }
}

function saveBackupMesStatus(status) {
  fs.mkdirSync(path.dirname(BACKUP_MONTH_FILE), { recursive: true });
  fs.writeFileSync(BACKUP_MONTH_FILE, `${JSON.stringify(status, null, 2)}\n`, "utf8");
}

function sobrescreverMensagemBackupMes(mensagem, statusExecucao = null) {
  const status = loadBackupMesStatus();
  status.mensagem = String(mensagem || "").trim();
  if (statusExecucao) {
    status.status_execucao = statusExecucao;
  }
  saveBackupMesStatus(status);
}

function saveAccountingEmailTestStatus(status) {
  fs.mkdirSync(path.dirname(ACCOUNTING_EMAIL_TEST_FILE), { recursive: true });
  fs.writeFileSync(ACCOUNTING_EMAIL_TEST_FILE, `${JSON.stringify(status, null, 2)}\n`, "utf8");
}

function resetBackupMesStatusForStart(totalEmpresas = 0) {
  const status = backupMesVazio();
  status.status_execucao = "executando";
  status.mensagem = "Iniciando verificacao do backup do mes...";
  status.total_planilha = totalEmpresas;
  status.total_sem_backup_mes = 0;
  status.empresas_sem_backup_mes = [];
  status.progresso = {
    atual: 0,
    total: totalEmpresas,
    percentual: 0,
    status: "Preparando a verificacao das empresas.",
  };
  saveBackupMesStatus(status);
}

function sendJson(response, payload, statusCode = 200) {
  response.writeHead(statusCode, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store",
  });
  response.end(JSON.stringify(payload));
}

function sendText(response, text, statusCode = 200) {
  response.writeHead(statusCode, {
    "Content-Type": "text/plain; charset=utf-8",
    "Cache-Control": "no-store",
  });
  response.end(text);
}

function encodeDownloadFilename(fileName) {
  return encodeURIComponent(fileName).replace(/['()]/g, escape).replace(/\*/g, "%2A");
}

function sendFile(response, absolutePath, options = {}) {
  const extension = path.extname(absolutePath).toLowerCase();
  const contentTypes = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".txt": "text/plain; charset=utf-8",
    ".csv": "text/csv; charset=utf-8",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".pdf": "application/pdf",
    ".zip": "application/zip",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
  };

  const contentType = contentTypes[extension] || "application/octet-stream";
  const stream = fs.createReadStream(absolutePath);
  stream.on("open", () => {
    const headers = {
      "Content-Type": contentType,
      "Cache-Control": "no-store",
    };
    if (options.download) {
      const fileName = path.basename(absolutePath);
      const fallbackName = fileName.replace(/[^\x20-\x7E]/g, "_").replace(/"/g, "");
      headers["Content-Disposition"] = `attachment; filename="${fallbackName}"; filename*=UTF-8''${encodeDownloadFilename(fileName)}`;
    }
    response.writeHead(200, headers);
  });
  stream.on("error", () => {
    sendText(response, "Erro ao ler arquivo.", 500);
  });
  stream.pipe(response);
}

function isPathInside(targetPath, rootPath) {
  const target = path.resolve(targetPath);
  const root = path.resolve(rootPath);
  const normalizedRoot = root.endsWith(path.sep) ? root : `${root}${path.sep}`;
  return target === root || target.startsWith(normalizedRoot);
}

function safeResolve(targetPath, rootPath = BASE_DIR) {
  if (!targetPath) {
    return null;
  }
  const root = path.resolve(rootPath);
  const target = path.isAbsolute(targetPath)
    ? path.resolve(targetPath)
    : path.resolve(root, targetPath);
  if (!isPathInside(target, BASE_DIR)) {
    return null;
  }
  if (!path.isAbsolute(targetPath) && !isPathInside(target, root)) {
    return null;
  }
  return target;
}

function limparDiretorioConteudo(targetDir, rootDir = PROCESS_DIR) {
  const resolvedTarget = path.resolve(targetDir);
  const resolvedRoot = path.resolve(rootDir);

  if (!isPathInside(resolvedTarget, resolvedRoot) || resolvedTarget === resolvedRoot) {
    throw new Error(`Diretorio inseguro para limpeza: ${resolvedTarget}`);
  }

  fs.mkdirSync(resolvedTarget, { recursive: true });

  for (const item of fs.readdirSync(resolvedTarget)) {
    fs.rmSync(path.join(resolvedTarget, item), { recursive: true, force: true });
  }
}

function criarDiretorioTempExecucaoXml() {
  fs.mkdirSync(TEMP_BD_DIR, { recursive: true });
  const timestamp = new Date().toISOString().replace(/[-:.TZ]/g, "");
  const uniqueSuffix = `${process.pid}_${Math.random().toString(36).slice(2, 8)}`;
  const executionDir = path.join(TEMP_BD_DIR, `_execucao_${timestamp}_${uniqueSuffix}`);
  fs.mkdirSync(executionDir, { recursive: true });
  return executionDir;
}

function requestPath(urlPath) {
  return decodeURIComponent((urlPath || "").replace(/^\/+/, ""));
}

function readJsonBody(request) {
  return new Promise((resolve, reject) => {
    let body = "";

    request.on("data", (chunk) => {
      body += chunk.toString();
      if (body.length > 65536) {
        reject(new Error("Corpo da requisicao excedeu o limite permitido."));
        request.destroy();
      }
    });

    request.on("end", () => {
      if (!body.trim()) {
        resolve({});
        return;
      }

      try {
        resolve(JSON.parse(body));
      } catch {
        reject(new Error("Corpo JSON invalido."));
      }
    });

    request.on("error", (error) => {
      reject(error);
    });
  });
}

function startManagedProcess(managedProcess, options = {}) {
  if (managedProcess.state.running) {
    return {
      ok: false,
      statusCode: 409,
      message: `Ja existe um ${managedProcess.label} em andamento.`,
    };
  }

  if (!fs.existsSync(managedProcess.scriptPath)) {
    return {
      ok: false,
      statusCode: 404,
      message: `Arquivo nao encontrado: ${managedProcess.scriptPath}`,
    };
  }

  const mergedEnv = { ...process.env, ...(options.env || {}) };
  let child = null;

  try {
    child = spawn(PYTHON_CMD, [managedProcess.scriptPath], {
      cwd: BASE_DIR,
      env: mergedEnv,
      windowsHide: false,
      shell: false,
    });
  } catch (error) {
    return {
      ok: false,
      statusCode: 500,
      message: `Falha ao iniciar ${managedProcess.label}: ${error.message}`,
    };
  }

  managedProcess.child = child;
  managedProcess.state.running = true;
  managedProcess.state.pid = child.pid || null;
  managedProcess.state.started_at = new Date().toISOString();
  managedProcess.state.finished_at = "";
  managedProcess.state.exit_code = null;
  managedProcess.state.error = "";
  managedProcess.state.stop_requested = false;

  child.stdout.on("data", (chunk) => {
    process.stdout.write(chunk.toString());
  });

  child.stderr.on("data", (chunk) => {
    process.stderr.write(chunk.toString());
  });

  child.on("error", (error) => {
    managedProcess.state.running = false;
    managedProcess.state.pid = null;
    managedProcess.state.finished_at = new Date().toISOString();
    managedProcess.state.error = error.message;
    managedProcess.child = null;
    if (typeof options.onError === "function") {
      try {
        options.onError(error, managedProcess);
      } catch (callbackError) {
        process.stderr.write(`${callbackError.stack || callbackError.message}\n`);
      }
    }
  });

  child.on("exit", (code) => {
    const stopRequested = managedProcess.state.stop_requested;
    managedProcess.state.running = false;
    managedProcess.state.pid = null;
    managedProcess.state.finished_at = new Date().toISOString();
    managedProcess.state.exit_code = code;
    managedProcess.child = null;
    if (typeof options.onExit === "function") {
      try {
        options.onExit(code, managedProcess, { stopRequested });
      } catch (callbackError) {
        process.stderr.write(`${callbackError.stack || callbackError.message}\n`);
      }
    }
  });

  return {
    ok: true,
    statusCode: 202,
    message: options.successMessage || `${managedProcess.label} iniciado com sucesso.`,
  };
}

function stopManagedProcess(managedProcess) {
  if (!managedProcess.state.running || !managedProcess.child) {
    return {
      ok: false,
      statusCode: 409,
      message: `Nenhum ${managedProcess.label} em andamento para interromper.`,
    };
  }

  try {
    managedProcess.state.stop_requested = true;

    if (process.platform === "win32" && managedProcess.child.pid) {
      const killer = spawn("taskkill", ["/PID", `${managedProcess.child.pid}`, "/T", "/F"], {
        windowsHide: true,
        stdio: "ignore",
      });
      killer.unref();
    } else {
      managedProcess.child.kill("SIGTERM");
    }

    return {
      ok: true,
      statusCode: 202,
      message: `Solicitacao de parada do ${managedProcess.label} enviada com sucesso.`,
    };
  } catch (error) {
    managedProcess.state.stop_requested = false;
    return {
      ok: false,
      statusCode: 500,
      message: `Falha ao interromper ${managedProcess.label}: ${error.message}`,
    };
  }
}

function startXmlProcess(options = {}) {
  if (xmlProcess.state.running) {
    return {
      ok: false,
      statusCode: 409,
      message: `Ja existe um ${xmlProcess.label} em andamento.`,
    };
  }

  if (backupProcess.state.running) {
    return {
      ok: false,
      statusCode: 409,
      message: "Aguarde a finalizacao da verificacao do backup do mes antes de iniciar o processamento.",
    };
  }

  if (accountingEmailTestRunning) {
    return {
      ok: false,
      statusCode: 409,
      message: "Aguarde a finalizacao do envio para a contabilidade antes de iniciar o processamento.",
    };
  }

  let xmlTempDir = "";
  try {
    xmlTempDir = criarDiretorioTempExecucaoXml();
  } catch (error) {
    return {
      ok: false,
      statusCode: 500,
      message: `Falha ao preparar a pasta temporaria do processamento: ${error.message}`,
    };
  }

  const automaticAccountingCodes = Array.isArray(options.automaticAccountingCodes)
    ? options.automaticAccountingCodes.map((item) => normalizarCodigoEmpresaFluxo(item)).filter(Boolean)
    : [];

  return startManagedProcess(xmlProcess, {
    successMessage: "Processamento iniciado com sucesso.",
    env: {
      [XML_TEMP_DIR_ENV]: xmlTempDir,
    },
    onExit: (code, managedProcess, details = {}) => {
      if (typeof options.onExit === "function") {
        options.onExit(code, managedProcess, details);
      }

      if (!automaticAccountingCodes.length) {
        return;
      }

      if (details.stopRequested) {
        sobrescreverMensagemBackupMes(
          "O processamento automatico foi interrompido antes de iniciar o envio para a contabilidade.",
          "concluido",
        );
        limparFluxoAutomaticoBackups();
        return;
      }

      if (code !== 0) {
        sobrescreverMensagemBackupMes(
          `O processamento automatico terminou com erro (codigo ${code}). O envio para a contabilidade nao foi iniciado.`,
          "erro",
        );
        limparFluxoAutomaticoBackups();
        return;
      }

      void iniciarEnvioAutomaticoContabilidade(automaticAccountingCodes);
    },
  });
}

function iniciarProcessamentoAutomaticoAposBackup() {
  if (xmlProcess.state.running) {
    limparFluxoAutomaticoBackups();
    sobrescreverMensagemBackupMes(
      "Verificacao de backup do mes concluida. O processamento das bases nao foi iniciado automaticamente porque ja havia outro processamento em andamento.",
    );
    return;
  }

  const codigosSelecionados = automaticBackupFlow.active ? automaticBackupFlow.selectedCodes : [];
  const startResult = startXmlProcess({
    automaticAccountingCodes: codigosSelecionados,
  });
  if (startResult.ok) {
    sobrescreverMensagemBackupMes(
      "Verificacao de backup do mes concluida. Processamento das bases iniciado automaticamente e o envio para a contabilidade sera executado ao final.",
    );
    return;
  }

  limparFluxoAutomaticoBackups();
  sobrescreverMensagemBackupMes(
    `Verificacao de backup do mes concluida, mas nao foi possivel iniciar o processamento automaticamente: ${startResult.message}`,
  );
}

function resolverCredenciaisBackups(credentials = {}) {
  const manualLogin = String(credentials.login || "").trim();
  const manualPassword = String(credentials.password || "");

  if (manualLogin && manualPassword.trim()) {
    return {
      login: manualLogin,
      password: manualPassword,
      source: "request",
    };
  }

  if (process.env.PORTAL_LOGIN && process.env.PORTAL_PASSWORD) {
    return {
      login: process.env.PORTAL_LOGIN,
      password: process.env.PORTAL_PASSWORD,
      source: "environment",
    };
  }

  return null;
}

function resolverCodigosSelecionadosBackups(credentials = {}) {
  const codigosBrutos = Array.isArray(credentials.selected_codes) ? credentials.selected_codes : [];
  const codigos = [];
  const vistos = new Set();

  for (const item of codigosBrutos) {
    const codigo = String(item || "").replace(/\D/g, "");
    if (!codigo || vistos.has(codigo)) {
      continue;
    }
    vistos.add(codigo);
    codigos.push(codigo);
  }

  return codigos;
}

function resolverCodigoUnicoBackup(valor) {
  return String(valor || "").replace(/\D/g, "").trim();
}

function resolverDocumentosManuais(payload = {}) {
  const origem = Array.isArray(payload.manual_documents)
    ? payload.manual_documents
    : String(payload.manual_documents || "").split(/[;,|]+/);
  const aceitos = new Set(["nfe", "nfce", "cte", "nf_entrada", "sem_movimentacao"]);
  const documentos = [];
  const vistos = new Set();

  for (const item of origem) {
    let documento = String(item || "").trim().toLowerCase();
    if (!documento) {
      continue;
    }
    if (["sem movimentacao", "sem-movimentacao", "sem_movimento"].includes(documento)) {
      documento = "sem_movimentacao";
    }
    if (!aceitos.has(documento) || vistos.has(documento)) {
      continue;
    }
    vistos.add(documento);
    documentos.push(documento);
  }

  if (vistos.has("sem_movimentacao")) {
    return ["sem_movimentacao"];
  }

  return documentos;
}

function validarCredenciaisBackups(credentials = {}) {
  if (resolverCredenciaisBackups(credentials)) {
    return null;
  }
  return (
    "Informe login e senha no painel Verificar backup do mes para iniciar essa verificacao pela web."
  );
}

function startBackupProcess(credentials = {}) {
  const credentialsError = validarCredenciaisBackups(credentials);
  if (credentialsError) {
    return { ok: false, statusCode: 400, message: credentialsError };
  }

  if (xmlProcess.state.running) {
    return {
      ok: false,
      statusCode: 409,
      message: "Aguarde a finalizacao do processamento atual antes de iniciar a verificacao do backup do mes.",
    };
  }

  if (accountingEmailTestRunning) {
    return {
      ok: false,
      statusCode: 409,
      message: "Aguarde a finalizacao do envio para a contabilidade antes de iniciar a verificacao do backup do mes.",
    };
  }

  if (backupProcess.state.running) {
    return {
      ok: false,
      statusCode: 409,
      message: `Ja existe um ${backupProcess.label} em andamento.`,
    };
  }

  const resolvedCredentials = resolverCredenciaisBackups(credentials);
  const selectedCodes = resolverCodigosSelecionadosBackups(credentials);
  if (!selectedCodes.length) {
    return {
      ok: false,
      statusCode: 400,
      message: "Selecione pelo menos uma empresa na grade antes de iniciar a verificacao.",
    };
  }

  try {
    resetBackupMesStatusForStart(selectedCodes.length);
  } catch (error) {
    return {
      ok: false,
      statusCode: 500,
      message: `Falha ao limpar os resultados anteriores do backup do mes: ${error.message}`,
    };
  }

  definirFluxoAutomaticoBackups(selectedCodes);

  const startResult = startManagedProcess(backupProcess, {
    successMessage: "Verificacao de backup do mes iniciada com sucesso.",
    env: {
      MONITOR_MANAGED: "1",
      PORTAL_LOGIN: resolvedCredentials.login,
      PORTAL_PASSWORD: resolvedCredentials.password,
      BACKUP_SELECTED_CODES: selectedCodes.join(","),
    },
    onExit: (code, managedProcess, details = {}) => {
      if (details.stopRequested || code !== 0) {
        limparFluxoAutomaticoBackups();
        return;
      }
      iniciarProcessamentoAutomaticoAposBackup();
    },
  });

  if (!startResult.ok) {
    limparFluxoAutomaticoBackups();
    try {
      const statusErro = backupMesVazio();
      statusErro.status_execucao = "erro";
      statusErro.mensagem = startResult.message;
      saveBackupMesStatus(statusErro);
    } catch {
      // Se a restauracao falhar, mantemos o erro original do inicio.
    }
  }

  return startResult;
}

function stopXmlProcess() {
  return stopManagedProcess(xmlProcess);
}

function stopBackupProcess() {
  return stopManagedProcess(backupProcess);
}

function runPythonJsonScript(scriptPath, extraEnv = {}) {
  return new Promise((resolve, reject) => {
    if (!fs.existsSync(scriptPath)) {
      reject(new Error(`Arquivo nao encontrado: ${scriptPath}`));
      return;
    }

    let stdout = "";
    let stderr = "";
    const child = spawn(PYTHON_CMD, [scriptPath], {
      cwd: BASE_DIR,
      env: { ...process.env, ...extraEnv },
      windowsHide: true,
      shell: false,
    });

    child.stdout.on("data", (chunk) => {
      stdout += chunk.toString();
    });

    child.stderr.on("data", (chunk) => {
      stderr += chunk.toString();
    });

    child.on("error", (error) => {
      reject(error);
    });

    child.on("exit", (code) => {
      if (code !== 0) {
        reject(new Error(stderr.trim() || `O script ${path.basename(scriptPath)} falhou com codigo ${code}.`));
        return;
      }

      try {
        resolve(JSON.parse(stdout));
      } catch (error) {
        reject(new Error(`Nao foi possivel interpretar a saida JSON de ${path.basename(scriptPath)}.`));
      }
    });
  });
}

function carregarEmpresasBackup(selectedCodes = []) {
  const codigos = Array.isArray(selectedCodes)
    ? selectedCodes.map((item) => resolverCodigoUnicoBackup(item)).filter(Boolean)
    : [];
  const extraEnv = {
    GERENCIADOR_FDB_PATH: BACKUP_DATABASE_PATH,
  };

  if (codigos.length) {
    extraEnv.BACKUP_SELECTED_CODES = codigos.join(",");
  }

  return runPythonJsonScript(BACKUP_COMPANIES_SCRIPT, extraEnv);
}

function carregarControleEnvios() {
  return runPythonJsonScript(DELIVERY_CONTROL_SCRIPT, {
    GERENCIADOR_FDB_PATH: BACKUP_DATABASE_PATH,
  });
}

async function startAccountingEmailTest(payload = {}) {
  const selectedBackups = normalizarAccountingSelectedBackups(payload.selected_backups);
  if (!selectedBackups.length) {
    return {
      ok: false,
      statusCode: 400,
      message: "Selecione pelo menos uma empresa para enviar a contabilidade.",
      status: loadAccountingEmailTestStatus(),
    };
  }
  if (xmlProcess.state.running || backupProcess.state.running) {
    return {
      ok: false,
      statusCode: 409,
      message: "Aguarde a finalizacao do processamento atual antes de enviar para a contabilidade.",
      status: loadAccountingEmailTestStatus(),
    };
  }

  if (accountingEmailTestRunning) {
    return {
      ok: false,
      statusCode: 409,
      message: "Ja existe um envio para a contabilidade em andamento.",
      status: loadAccountingEmailTestStatus(),
    };
  }

  accountingEmailTestRunning = true;
  const startedAt = new Date().toISOString();
  const pendingStatus = accountingEmailTestVazio();
  pendingStatus.status_execucao = "executando";
  pendingStatus.mensagem =
    `Preparando ${selectedBackups.length} empresa(s) para enviar ao contador de cada uma.`;
  pendingStatus.iniciado_em = startedAt;
  pendingStatus.atualizado_em = startedAt;
  pendingStatus.destinatario = ACCOUNTING_DESTINATION_LABEL;
  pendingStatus.total_empresas_selecionadas = selectedBackups.length;
  saveAccountingEmailTestStatus(pendingStatus);

  try {
    const result = await runPythonJsonScript(ACCOUNTING_EMAIL_TEST_SCRIPT, {
      [ACCOUNTING_SELECTED_BACKUPS_ENV]: JSON.stringify(selectedBackups),
    });
    const finishedAt = new Date().toISOString();
    const finalStatus = {
      ...accountingEmailTestVazio(),
      ...result,
      status_execucao: result.status_execucao || "concluido",
      iniciado_em: startedAt,
      atualizado_em: finishedAt,
      finalizado_em: finishedAt,
      destinatario: result.destinatario || ACCOUNTING_DESTINATION_LABEL,
    };
    saveAccountingEmailTestStatus(finalStatus);
    return {
      ok: true,
      statusCode: 200,
      message: finalStatus.mensagem,
      status: finalStatus,
    };
  } catch (error) {
    const finishedAt = new Date().toISOString();
    const errorStatus = {
      ...accountingEmailTestVazio(),
      status_execucao: "erro",
      mensagem: error.message || "Falha ao preparar o envio para a contabilidade.",
      iniciado_em: startedAt,
      atualizado_em: finishedAt,
      finalizado_em: finishedAt,
      destinatario: ACCOUNTING_DESTINATION_LABEL,
      total_empresas_selecionadas: selectedBackups.length,
    };
    saveAccountingEmailTestStatus(errorStatus);
    return {
      ok: false,
      statusCode: 500,
      message: errorStatus.mensagem,
      status: errorStatus,
    };
  } finally {
    accountingEmailTestRunning = false;
  }
}

async function updateManualBackupSend(payload = {}, requester = {}) {
  const selectedCodes = resolverCodigosSelecionadosBackups(payload);
  const action = String(payload.action || "register").trim().toLowerCase();
  const manualDocuments = resolverDocumentosManuais(payload);

  if (!selectedCodes.length) {
    return {
      ok: false,
      statusCode: 400,
      message: "Selecione pelo menos uma empresa para atualizar o registro manual.",
    };
  }

  if (!["register", "remove"].includes(action)) {
    return {
      ok: false,
      statusCode: 400,
      message: "Acao manual invalida. Use register ou remove.",
    };
  }

  if (action === "register" && !manualDocuments.length) {
    return {
      ok: false,
      statusCode: 400,
      message: "Selecione ao menos um documento fiscal antes de registrar.",
    };
  }

  if (xmlProcess.state.running || backupProcess.state.running || accountingEmailTestRunning) {
    return {
      ok: false,
      statusCode: 409,
      message: "Aguarde a finalizacao dos processos atuais antes de alterar o registro manual.",
    };
  }

  try {
    const result = await runPythonJsonScript(BACKUP_MANUAL_REGISTER_SCRIPT, {
      GERENCIADOR_FDB_PATH: BACKUP_DATABASE_PATH,
      BACKUP_SELECTED_CODES: selectedCodes.join(","),
      MANUAL_ACTION: action,
      MANUAL_DOCUMENTOS: manualDocuments.join(","),
      MANUAL_RESPONSAVEL: String(requester.identifier || "").trim(),
      MANUAL_RESPONSAVEL_HOSTNAME: String(requester.machine_name || "").trim(),
      MANUAL_RESPONSAVEL_IP: String(requester.ip || "").trim(),
      MANUAL_RESPONSAVEL_USER_AGENT: String(requester.user_agent || "").trim(),
    });
    return {
      ok: true,
      statusCode: 200,
      message: result.mensagem || "Registro manual atualizado com sucesso.",
      result,
    };
  } catch (error) {
    return {
      ok: false,
      statusCode: 500,
      message: error.message || "Falha ao atualizar o registro manual.",
    };
  }
}

function clearRecords() {
  if (xmlProcess.state.running || backupProcess.state.running || accountingEmailTestRunning) {
    return {
      ok: false,
      statusCode: 409,
      message: "Nao e possivel limpar os registros durante um processamento em andamento.",
    };
  }

  try {
    fs.mkdirSync(path.dirname(STATUS_FILE), { recursive: true });
    fs.writeFileSync(STATUS_FILE, `${JSON.stringify(statusVazio(), null, 2)}\n`, "utf8");
    fs.writeFileSync(BACKUP_MONTH_FILE, `${JSON.stringify(backupMesVazio(), null, 2)}\n`, "utf8");
    fs.writeFileSync(
      ACCOUNTING_EMAIL_TEST_FILE,
      `${JSON.stringify(accountingEmailTestVazio(), null, 2)}\n`,
      "utf8",
    );
    resetManagedProcess(xmlProcess);
    resetManagedProcess(backupProcess);
    accountingEmailTestRunning = false;
    return {
      ok: true,
      statusCode: 200,
      message: "Registros do monitor limpos com sucesso.",
    };
  } catch (error) {
    return {
      ok: false,
      statusCode: 500,
      message: `Falha ao limpar os registros: ${error.message}`,
    };
  }
}

const server = http.createServer((request, response) => {
  const url = new URL(request.url || "/", `http://${request.headers.host || "localhost"}`);
  const pathname = url.pathname;

  if (pathname === "/api/status") {
    sendJson(response, {
      ...loadStatus(),
      portal_backup_mes: loadBackupMesStatus(),
      email_contabilidade_teste: loadAccountingEmailTestStatus(),
    });
    return;
  }

  if (pathname === "/api/meta") {
    sendJson(response, {
      access_url: `http://${localIp()}:${PORT}`,
      host: HOST,
      port: PORT,
      process: xmlProcess.state,
      xml_process: xmlProcess.state,
      backup_process: backupProcess.state,
      backup_database_path: BACKUP_DATABASE_PATH,
      backup_credentials_configured: !validarCredenciaisBackups(),
      backup_manual_credentials_supported: true,
      internal_delivery_control_db: INTERNAL_DELIVERY_CONTROL_DB,
      accounting_email_test_running: accountingEmailTestRunning,
      accounting_email_test_recipient: ACCOUNTING_DESTINATION_LABEL,
      python_command: PYTHON_CMD,
    });
    return;
  }

  if (pathname === "/api/start" && request.method === "POST") {
    const startResult = startXmlProcess();
    sendJson(
      response,
      {
        ok: startResult.ok,
        message: startResult.message,
        process: xmlProcess.state,
      },
      startResult.statusCode,
    );
    return;
  }

  if (pathname === "/api/stop" && request.method === "POST") {
    const stopResult = stopXmlProcess();
    sendJson(
      response,
      {
        ok: stopResult.ok,
        message: stopResult.message,
        process: xmlProcess.state,
      },
      stopResult.statusCode,
    );
    return;
  }

  if (pathname === "/api/start-backups" && request.method === "POST") {
    readJsonBody(request)
      .then((payload) => {
        const startResult = startBackupProcess(payload);
        sendJson(
          response,
          {
            ok: startResult.ok,
            message: startResult.message,
            process: backupProcess.state,
          },
          startResult.statusCode,
        );
      })
      .catch((error) => {
        sendJson(
          response,
          {
            ok: false,
            message: error.message,
            process: backupProcess.state,
          },
          400,
        );
      });
    return;
  }

  if (pathname === "/api/stop-backups" && request.method === "POST") {
    const stopResult = stopBackupProcess();
    sendJson(
      response,
      {
        ok: stopResult.ok,
        message: stopResult.message,
        process: backupProcess.state,
      },
      stopResult.statusCode,
    );
    return;
  }

  if (pathname === "/api/backup-empresas") {
    const codigo = resolverCodigoUnicoBackup(url.searchParams.get("codigo") || "");
    carregarEmpresasBackup(codigo ? [codigo] : [])
      .then((empresas) => {
        sendJson(response, {
          ok: true,
          ...empresas,
        });
      })
      .catch((error) => {
        sendJson(
          response,
          {
            ok: false,
            message: error.message,
          },
          500,
        );
      });
    return;
  }

  if (pathname === "/api/controle-envios") {
    carregarControleEnvios()
      .then((payload) => {
        sendJson(response, {
          ok: true,
          ...payload,
        });
      })
      .catch((error) => {
        sendJson(
          response,
          {
            ok: false,
            message: error.message,
          },
          500,
        );
      });
    return;
  }

  if (pathname === "/api/send-accounting-test" && request.method === "POST") {
    readJsonBody(request)
      .then((payload) => startAccountingEmailTest(payload))
      .then((startResult) => {
        sendJson(
          response,
          {
            ok: startResult.ok,
            message: startResult.message,
            status: startResult.status,
          },
          startResult.statusCode,
        );
      })
      .catch((error) => {
        sendJson(
          response,
          {
            ok: false,
            message: error.message,
            status: loadAccountingEmailTestStatus(),
          },
          500,
        );
      });
    return;
  }

  if (pathname === "/api/manual-backup-send" && request.method === "POST") {
    readJsonBody(request)
      .then(async (payload) => {
        const requester = await resolverResponsavelBaixaManual(request);
        return updateManualBackupSend(payload, requester);
      })
      .then((result) => {
        sendJson(
          response,
          {
            ok: result.ok,
            message: result.message,
            result: result.result || null,
          },
          result.statusCode,
        );
      })
      .catch((error) => {
        sendJson(
          response,
          {
            ok: false,
            message: error.message,
            result: null,
          },
          500,
        );
      });
    return;
  }

  if (pathname === "/api/clear" && request.method === "POST") {
    const clearResult = clearRecords();
    sendJson(
      response,
      {
        ok: clearResult.ok,
        message: clearResult.message,
        process: xmlProcess.state,
      },
      clearResult.statusCode,
    );
    return;
  }

  if (pathname === "/") {
    const htmlPath = safeResolve("monitor.html", path.join(BASE_DIR, "templates"));
    if (!htmlPath || !fs.existsSync(htmlPath)) {
      sendText(response, "Pagina do monitor nao encontrada.", 404);
      return;
    }
    sendFile(response, htmlPath);
    return;
  }

  if (pathname === "/controle-envios") {
    const htmlPath = safeResolve("controle_envios.html", path.join(BASE_DIR, "templates"));
    if (!htmlPath || !fs.existsSync(htmlPath)) {
      sendText(response, "Pagina de controle de envios nao encontrada.", 404);
      return;
    }
    sendFile(response, htmlPath);
    return;
  }

  if (pathname.startsWith("/static/")) {
    const relativeTarget = requestPath(pathname.replace(/^\/static\//, ""));
    const absolutePath = safeResolve(relativeTarget, path.join(BASE_DIR, "static"));
    if (!absolutePath || !fs.existsSync(absolutePath) || !fs.statSync(absolutePath).isFile()) {
      sendText(response, "Arquivo estatico nao encontrado.", 404);
      return;
    }
    sendFile(response, absolutePath);
    return;
  }

  if (pathname.startsWith("/arquivo/")) {
    const relativeTarget = requestPath(pathname.replace(/^\/arquivo\//, ""));
    const absolutePath = safeResolve(relativeTarget);
    if (!absolutePath || !fs.existsSync(absolutePath) || !fs.statSync(absolutePath).isFile()) {
      sendText(response, "Arquivo nao encontrado.", 404);
      return;
    }
    sendFile(response, absolutePath);
    return;
  }

  if (pathname.startsWith("/download/")) {
    const relativeTarget = requestPath(pathname.replace(/^\/download\//, ""));
    const absolutePath = safeResolve(relativeTarget);
    if (!absolutePath || !fs.existsSync(absolutePath) || !fs.statSync(absolutePath).isFile()) {
      sendText(response, "Arquivo nao encontrado.", 404);
      return;
    }
    sendFile(response, absolutePath, { download: true });
    return;
  }

  sendText(response, "Rota nao encontrada.", 404);
});

server.listen(PORT, HOST, () => {
  console.log(`Monitor Node disponivel em http://${localIp()}:${PORT}`);
  if (PORT === 101) {
    console.log("Aviso: a porta 101 costuma ser bloqueada por navegadores com ERR_UNSAFE_PORT.");
    console.log("Recomendacao: use uma porta segura, como 8081, 3000 ou 3001.");
  }
  console.log(`Se outras pessoas nao conseguirem acessar, libere a porta ${PORT} no firewall do Windows.`);
});

process.on("exit", () => {
  if (xmlProcess.child && xmlProcess.state.running) {
    xmlProcess.child.kill();
  }
  if (backupProcess.child && backupProcess.state.running) {
    backupProcess.child.kill();
  }
});

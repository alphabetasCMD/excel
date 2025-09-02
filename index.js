import 'dotenv/config';
import qrcode from 'qrcode-terminal';
import pkg from 'whatsapp-web.js';
import XLSX from 'xlsx';
import chokidar from 'chokidar';
import dayjs from 'dayjs';

const { Client, LocalAuth } = pkg;
const EXCEL_PATH = process.env.EXCEL_PATH || './dados/status.xlsx';
const SHEET_NAME = process.env.SHEET_NAME || 'Pedidos';
const BOT_NAME = process.env.BOT_NAME || 'Bot da Fábrica';
const DRY_RUN = `${process.env.DRY_RUN}`.toLowerCase() === 'true';
const COUNTRY_CODE = process.env.COUNTRY_CODE || '55'; // Brasil por padrão
const HEADLESS = `${process.env.HEADLESS || 'true'}`.toLowerCase() === 'true';

const WATCH_USE_POLLING = `${process.env.WATCH_USE_POLLING || 'true'}`.toLowerCase() === 'true';
const WATCH_POLLING_INTERVAL_MS = parseInt(process.env.WATCH_POLLING_INTERVAL_MS || '1000', 10);
const WATCH_DEBOUNCE_MS = parseInt(process.env.WATCH_DEBOUNCE_MS || '500', 10);

const READY_TIMEOUT_MS = parseInt(process.env.READY_TIMEOUT_MS || '120000', 10); // 2 minutos
const RESTART_BACKOFF_MS = parseInt(process.env.RESTART_BACKOFF_MS || '5000', 10); // 5s

/* ========================= Estado ========================= */
let client = null;
let readyCalled = false;
let currentRestartBackoff = RESTART_BACKOFF_MS;
let readyWatchdogTimer = null;

// Cache para evitar reenvio desnecessário
const lastStatus = new Map();
// Lock para evitar corrida em leituras simultâneas
let scanning = false;

/* ========================= Utils ========================= */
const logTs = (level, msg) => {
    const ts = dayjs().format('YYYY-MM-DD HH:mm:ss');
    console.log(`[${ts}] [${level}] ${msg}`);
};

const formatPhone = (raw) => {
    const digits = String(raw || '').replace(/\D/g, '');
    if (!digits) return '';
    // Se já começar com o DDI (ex.: 55...), mantém
    if (digits.length >= 12 && digits.startsWith(COUNTRY_CODE)) return digits;
    // Se não vier com DDI e aparenta ser nacional, prefixa
    return `${COUNTRY_CODE}${digits}`;
};

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/* ========================= Excel ========================= */
function readSheet(filePath) {
    try {
        const wb = XLSX.readFile(filePath, { cellDates: true });
        const name = SHEET_NAME || wb.SheetNames[0];
        const ws = wb.Sheets[name];
        if (!ws) {
            logTs('ERRO', `Aba "${name}" não encontrada em ${filePath}. Abas disponíveis: ${wb.SheetNames.join(', ')}`);
            return [];
        }
        const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
        // Mapeia/normaliza colunas esperadas
        return rows.map((r, i) => ({
            _row: i + 2,
            OrderID: String(r.OrderID ? ? '').trim(),
            Cliente: String(r.Cliente ? ? '').trim(),
            Telefone: String(r.Telefone ? ? '').trim(),
            Item: String(r.Item ? ? '').trim(),
            Status: String(r.Status ? ? '').trim(),
        }));
    } catch (err) {
        logTs('ERRO', `Falha ao ler planilha (${filePath}): ${err.message}`);
        return [];
    }
}

/* ========================= Mensagens ========================= */
async function sendMessage(_client, telefone, cliente, orderID, item, status, prefix = '') {
    if (!_client) return;
    const normalized = formatPhone(telefone);
    if (!normalized) {
        logTs('WARN', `Telefone inválido/ausente para OrderID=${orderID}, cliente="${cliente}"`);
        return;
    }

    const mensagem =
        `${prefix || 'Atualização'}\n` +
        `Pedido *${orderID}* (${item})\n` +
        `Status atual: ${status}`;

    const chatId = `${normalized}@c.us`;

    if (DRY_RUN) {
        logTs('DRY_RUN', `Mock -> ${cliente || 'Cliente'} (${telefone}) :: ${mensagem}`);
        return;
    }

    try {
        await _client.sendMessage(chatId, mensagem);
        logTs('ENVIADO', `${cliente || 'Cliente'} (${telefone}) às ${dayjs().format('DD/MM/YYYY HH:mm')}`);
    } catch (err) {
        logTs('ERRO', `Falha ao enviar mensagem para ${telefone}: ${err?.message || err}`);
    }
}

/* ========================= Scanner ========================= */
async function scanAndNotify(_client, reason = 'manual/boot') {
    if (scanning) {
        logTs('INFO', `scanAndNotify ignorado (já em andamento) [razão: ${reason}]`);
        return;
    }
    scanning = true;
    try {
        const rows = readSheet(EXCEL_PATH);
        if (!rows.length) {
            logTs('WARN', 'Nenhuma linha válida encontrada na planilha.');
            return;
        }

        for (const r of rows) {
            const key = `${r.OrderID}@@${r.Item}`;
            const old = lastStatus.get(key);

            if (!r.OrderID) {
                logTs('WARN', `Linha ${r._row} ignorada: OrderID vazio.`);
                continue;
            }

            if (old === undefined) {
                // Primeira vez que vemos este pedido
                lastStatus.set(key, r.Status);
                await sendMessage(_client, r.Telefone, r.Cliente, r.OrderID, r.Item, r.Status, 'Novo pedido registrado:');
            } else if (old !== r.Status) {
                logTs('MUDANÇA', `Pedido ${r.OrderID} | ${r.Item}: ${old} -> ${r.Status}`);
                lastStatus.set(key, r.Status);
                await sendMessage(_client, r.Telefone, r.Cliente, r.OrderID, r.Item, r.Status);
            }
        }
    } catch (err) {
        logTs('ERRO', `scanAndNotify falhou: ${err?.message || err}`);
    } finally {
        scanning = false;
    }
}

/* ========================= Boot/Restart ========================= */
function startReadyWatchdog(tag = 'boot') {
    clearReadyWatchdog();
    readyWatchdogTimer = setTimeout(async() => {
        if (!readyCalled) {
            logTs('WARN', `Watchdog: 'ready' não disparou em ${READY_TIMEOUT_MS}ms (tag=${tag}). Reinicializando cliente...`);
            await restartClient('watchdog_timeout');
        }
    }, READY_TIMEOUT_MS);
}

function clearReadyWatchdog() {
    if (readyWatchdogTimer) {
        clearTimeout(readyWatchdogTimer);
        readyWatchdogTimer = null;
    }
}

async function restartClient(reason = 'unknown') {
    try {
        if (client) {
            logTs('INFO', `Encerrando cliente atual (motivo: ${reason})...`);
            try { await client.destroy(); } catch (_e) {}
            client = null;
            readyCalled = false;
        }
    } catch (err) {
        logTs('ERRO', `Erro ao destruir cliente: ${err?.message || err}`);
    }

    await sleep(currentRestartBackoff);
    logTs('INFO', `Reiniciando cliente após ${currentRestartBackoff}ms...`);
    currentRestartBackoff = Math.min(currentRestartBackoff * 2, 60000); // máx 60s
    bootClient();
}

function bootClient() {
    logTs('INFO', 'Inicializando cliente WhatsApp...');
    client = new Client({
        authStrategy: new LocalAuth({ dataPath: './storage' }),
        puppeteer: {
            headless: HEADLESS,
            args: [
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--disable-dev-shm-usage',
                '--disable-accelerated-2d-canvas',
                '--no-zygote',
                '--disable-gpu',
            ],
        },
    });

    // Eventos
    client.on('qr', (qr) => {
        logTs('INFO', '📲 QR Code gerado, escaneie no WhatsApp:');
        qrcode.generate(qr, { small: true });
    });

    client.on('loading_screen', (percent, message) => {
                logTs('INFO', `Carregando WhatsApp Web... ${percent || 0}% ${message ? `(${message})` : ''}`);
    // Caso famoso: travar em 99%. O watchdog vai reiniciar se 'ready' não vier.
  });

  client.on('auth_failure', (msg) => {
    logTs('ERRO', `Falha na autenticação: ${msg}`);
    // Força reiniciar para regenerar sessão/QR
    restartClient('auth_failure');
  });

  client.on('authenticated', () => {
    logTs('OK', 'Sessão autenticada ✅');
  });

  client.on('change_state', (state) => {
    logTs('INFO', `Estado do WhatsApp: ${state}`);
  });

  client.on('disconnected', (reason) => {
    logTs('WARN', `Bot desconectado: ${reason}`);
    restartClient(`disconnected_${reason}`);
  });

  client.on('ready', async () => {
    if (readyCalled) return;
    readyCalled = true;
    clearReadyWatchdog();
    currentRestartBackoff = RESTART_BACKOFF_MS; // zera backoff ao conseguir conectar
    logTs('OK', `${BOT_NAME} conectado e pronto! ✅`);

    // Primeira leitura/varredura
    await scanAndNotify(client, 'ready_boot');

    // Observa alterações na planilha (com debounce)
    const triggerScan = debounce(async () => {
      logTs('INFO', 'Planilha alterada — varrendo...');
      await scanAndNotify(client, 'watch_change');
    }, WATCH_DEBOUNCE_MS);

    chokidar
      .watch(EXCEL_PATH, {
        ignoreInitial: true,
        usePolling: WATCH_USE_POLLING,
        interval: WATCH_POLLING_INTERVAL_MS,
      })
      .on('change', () => triggerScan())
      .on('error', (err) => logTs('ERRO', `Watcher erro: ${err?.message || err}`));

    // Listener de mensagens (consulta por OrderID)
    client.on('message', async (msg) => {
      try {
        const text = (msg.body || '').trim();
        if (!text) return;

        // Comando de help simples
        if (/^help$/i.test(text)) {
          await msg.reply(
            [
              `*${BOT_NAME}*`,
              `Envie o *OrderID* para consultar o status.`,
              `Ex.: 12345`,
            ].join('\n')
          );
          return;
        }

        const rows = readSheet(EXCEL_PATH);
        const pedidos = rows.filter((r) => r.OrderID === text);

        if (pedidos.length > 0) {
          const lines = pedidos.map(
            (p) => `Pedido ${p.OrderID} (${p.Item})\nStatus atual: ${p.Status}`
          );
          const response = lines.join('\n\n');
          await msg.reply(response);
          logTs('RESPOSTA', `Pedido ${text} enviado para ${msg.from}`);
        } else {
          await msg.reply('Não encontramos nenhum pedido com esse ID.');
        }
      } catch (err) {
        logTs('ERRO', `Falha ao responder mensagem: ${err?.message || err}`);
      }
    });
  });

  // Inicia cliente e watchdog
  startReadyWatchdog('boot');
  client.initialize().catch((err) => {
    logTs('ERRO', `Falha ao inicializar cliente: ${err?.message || err}`);
    restartClient('init_failure');
  });
}

/* ========================= Helpers ========================= */
function debounce(fn, wait) {
  let t = null;
  return (...args) => {
    clearTimeout(t);
    t = setTimeout(() => fn.apply(null, args), wait);
  };
}

/* ========================= Main ========================= */
(async () => {
  logTs('INFO', `🚀 Iniciando ${BOT_NAME}...`);
  logTs('INFO', `Planilha: ${EXCEL_PATH} | Aba: ${SHEET_NAME}`);
  logTs('INFO', `DRY_RUN=${DRY_RUN} | HEADLESS=${HEADLESS} | COUNTRY_CODE=${COUNTRY_CODE}`);
  bootClient();
})();
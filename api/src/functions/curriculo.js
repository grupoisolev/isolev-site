// Trabalhe conosco: recebe o formulário, guarda o currículo no Blob (contêiner privado)
// e envia e-mail ao RH (com o currículo anexado) e a confirmação ao candidato,
// pela caixa nao-responda@ via Microsoft Graph.
//
// Configurações (Static Web App → Variáveis de ambiente):
//   GRAPH_TENANT_ID, GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET
//   MAIL_FROM   = nao-responda@isolev.com.br
//   MAIL_RH     = rh@isolev.com.br
//   CV_CONTAINER_URL = https://isolev.blob.core.windows.net/curriculos
//   CV_SAS      = sp=c...&sig=...   (SAS do contêiner, só permissão de criar)
//   CV_CONFIRMACAO = 1  (0 para não enviar confirmação ao candidato)
const { app } = require('@azure/functions');

const MAX = 3 * 1024 * 1024;
const TIPOS = {
  pdf: { mime: 'application/pdf', magic: [0x25, 0x50, 0x44, 0x46] },                       // %PDF
  doc: { mime: 'application/msword', magic: [0xd0, 0xcf, 0x11, 0xe0] },                     // OLE
  docx: { mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', magic: [0x50, 0x4b, 0x03, 0x04] } // ZIP
};
const AREAS = ['Engenharia e projetos', 'Obras e instalação', 'Manutenção', 'Administrativo e financeiro', 'Comercial', 'Outras'];
const recentes = new Map(); // limite simples por IP (por instância)

const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const limpa = (v, n) => String(v ?? '').replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n);
const slug = s => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 50) || 'candidato';
const resp = (status, obj) => ({ status, jsonBody: obj, headers: { 'Cache-Control': 'no-store' } });

async function tokenGraph() {
  const { GRAPH_TENANT_ID: t, GRAPH_CLIENT_ID: id, GRAPH_CLIENT_SECRET: sec } = process.env;
  const r = await fetch(`https://login.microsoftonline.com/${t}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: id, client_secret: sec, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' })
  });
  if (!r.ok) throw new Error('token ' + r.status + ' ' + (await r.text()).slice(0, 300));
  return (await r.json()).access_token;
}

async function enviar(token, msg) {
  const from = process.env.MAIL_FROM;
  const r = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(from)}/sendMail`, {
    method: 'POST',
    headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ message: msg, saveToSentItems: false })
  });
  if (!r.ok) throw new Error('sendMail ' + r.status + ' ' + (await r.text()).slice(0, 300));
}

async function guardar(nome, buf, mime, meta) {
  const base = process.env.CV_CONTAINER_URL, sas = process.env.CV_SAS;
  if (!base || !sas) return null;
  const headers = { 'x-ms-blob-type': 'BlockBlob', 'Content-Type': mime, 'x-ms-version': '2023-11-03' };
  for (const [k, v] of Object.entries(meta)) headers['x-ms-meta-' + k] = encodeURIComponent(v).slice(0, 1000);
  const r = await fetch(`${base}/${nome}?${sas.replace(/^\?/, '')}`, { method: 'PUT', headers, body: buf });
  if (!r.ok) throw new Error('blob ' + r.status + ' ' + (await r.text()).slice(0, 300));
  return nome;
}

const linha = (k, v) => v ? `<tr><td style="padding:8px 16px 8px 0;color:#8E8E8E;font-size:13px;vertical-align:top;white-space:nowrap">${k}</td><td style="padding:8px 0;font-size:15px;color:#141414">${v}</td></tr>` : '';
const moldura = corpo => `<div style="font-family:Segoe UI,Arial,sans-serif;max-width:620px;margin:0 auto;border-top:4px solid #E1000F;background:#fff">
<div style="padding:28px 32px 8px"><div style="font-size:12px;letter-spacing:2px;font-weight:700;color:#E1000F">GRUPO ISOLEV</div></div>
<div style="padding:0 32px 28px">${corpo}</div>
<div style="padding:16px 32px;background:#141414;color:#9A9A9A;font-size:12px">Isolev Soluções em Climatização LTDA · www.isolev.com.br</div></div>`;

app.http('curriculo', {
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: async (request, context) => {
    try {
      const ip = (request.headers.get('x-forwarded-for') || '').split(',')[0].trim() || 'x';
      const agora = Date.now();
      const lista = (recentes.get(ip) || []).filter(t => agora - t < 3600e3);
      if (lista.length >= 5) return resp(429, { erro: 'Muitos envios em pouco tempo. Tente novamente mais tarde.' });

      const ct = request.headers.get('content-type') || '';
      if (!ct.includes('multipart/form-data')) return resp(400, { erro: 'Envio inválido.' });
      if (Number(request.headers.get('content-length') || 0) > MAX + 200 * 1024) return resp(413, { erro: 'O arquivo tem mais de 3 MB.' });

      const form = await request.formData();
      // armadilhas para robôs: campo escondido preenchido ou envio rápido demais
      const t0 = Number(form.get('t0') || 0);
      if (limpa(form.get('site_url'), 10) || !t0 || agora - t0 < 4000) return resp(200, { ok: true });

      const d = {
        nome: limpa(form.get('nome'), 120), email: limpa(form.get('email'), 160).toLowerCase(),
        telefone: limpa(form.get('telefone'), 30), cidade: limpa(form.get('cidade'), 80),
        area: limpa(form.get('area'), 60), cargo: limpa(form.get('cargo'), 100),
        linkedin: limpa(form.get('linkedin'), 200), mensagem: String(form.get('mensagem') || '').trim().slice(0, 2000)
      };
      if (!d.nome || !d.telefone || !d.cidade || !d.cargo) return resp(400, { erro: 'Preencha todos os campos obrigatórios.' });
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(d.email)) return resp(400, { erro: 'Confira o seu e-mail.' });
      if (!AREAS.includes(d.area)) return resp(400, { erro: 'Selecione a área de interesse.' });
      if (d.linkedin && !/^https?:\/\//i.test(d.linkedin)) d.linkedin = 'https://' + d.linkedin;
      if (form.get('consentimento') !== 'sim') return resp(400, { erro: 'Para enviar, marque a autorização de uso dos dados.' });

      const arq = form.get('arquivo');
      if (!arq || typeof arq === 'string' || !arq.size) return resp(400, { erro: 'Anexe o seu currículo.' });
      if (arq.size > MAX) return resp(413, { erro: 'O arquivo tem mais de 3 MB. Salve o currículo em PDF para reduzir o tamanho.' });
      const ext = (arq.name.split('.').pop() || '').toLowerCase();
      const tipo = TIPOS[ext];
      const buf = Buffer.from(await arq.arrayBuffer());
      if (!tipo || !tipo.magic.every((b, i) => buf[i] === b)) return resp(400, { erro: 'O currículo precisa estar em PDF, DOC ou DOCX.' });

      const dt = new Date();
      const dataBR = dt.toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' });
      const stamp = dt.toISOString().replace(/[-:]/g, '').replace('T', '-').slice(0, 15);
      const nomeArq = `curriculo-${slug(d.nome)}.${ext}`;
      const blob = `${dt.getUTCFullYear()}/${String(dt.getUTCMonth() + 1).padStart(2, '0')}/${stamp}_${slug(d.nome)}_${Math.random().toString(36).slice(2, 8)}.${ext}`;

      await guardar(blob, buf, tipo.mime, { nome: d.nome, email: d.email, telefone: d.telefone, area: d.area, cargo: d.cargo, consentimento: 'sim ' + dt.toISOString() });

      const token = await tokenGraph();
      const tabela = '<table style="border-collapse:collapse;margin:8px 0 18px">' +
        linha('Nome', esc(d.nome)) + linha('E-mail', `<a href="mailto:${esc(d.email)}" style="color:#E1000F">${esc(d.email)}</a>`) +
        linha('Telefone', esc(d.telefone)) + linha('Cidade/UF', esc(d.cidade)) + linha('Área', esc(d.area)) +
        linha('Cargo pretendido', esc(d.cargo)) +
        linha('LinkedIn', d.linkedin ? `<a href="${esc(d.linkedin)}" style="color:#E1000F">${esc(d.linkedin)}</a>` : '') +
        linha('Recebido em', esc(dataBR)) + '</table>';
      const sobre = d.mensagem ? `<div style="font-size:13px;color:#8E8E8E;margin-bottom:6px">Sobre o candidato</div><div style="font-size:15px;line-height:1.6;white-space:pre-wrap;border-left:3px solid #E1000F;padding:4px 0 4px 14px">${esc(d.mensagem)}</div>` : '';

      await enviar(token, {
        subject: `Currículo — ${d.area} — ${d.nome}`,
        importance: 'normal',
        body: { contentType: 'HTML', content: moldura(`<h2 style="margin:8px 0 4px;font-size:22px;color:#141414">Novo currículo pelo site</h2><div style="color:#555;font-size:14px;margin-bottom:10px">Responda este e-mail para falar direto com o candidato.</div>${tabela}${sobre}<div style="margin-top:20px;font-size:12px;color:#8E8E8E">O candidato autorizou o uso dos dados para processos seletivos e a guarda por até 12 meses. Cópia guardada em: ${esc(blob)}</div>`) },
        toRecipients: [{ emailAddress: { address: process.env.MAIL_RH } }],
        replyTo: [{ emailAddress: { address: d.email, name: d.nome } }],
        attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: nomeArq, contentType: tipo.mime, contentBytes: buf.toString('base64') }]
      });

      if (process.env.CV_CONFIRMACAO !== '0') {
        try {
          await enviar(token, {
            subject: 'Recebemos o seu currículo — Grupo ISOLEV',
            body: { contentType: 'HTML', content: moldura(`<h2 style="margin:8px 0 12px;font-size:22px;color:#141414">Olá, ${esc(d.nome.split(' ')[0])}!</h2><p style="font-size:15px;line-height:1.7;color:#333;margin:0 0 14px">Recebemos o seu currículo para a área de <b>${esc(d.area)}</b>. Obrigado pelo interesse em fazer parte do Grupo ISOLEV.</p><p style="font-size:15px;line-height:1.7;color:#333;margin:0 0 14px">Nossa equipe de Recursos Humanos vai analisar o seu perfil e entra em contato se houver uma vaga compatível. Seu currículo fica guardado por até 12 meses.</p><p style="font-size:13px;line-height:1.6;color:#8E8E8E;margin:22px 0 0">Esta é uma mensagem automática; por favor, não responda. Para pedir a exclusão dos seus dados, escreva para rh@isolev.com.br.</p>`) },
            toRecipients: [{ emailAddress: { address: d.email, name: d.nome } }]
          });
        } catch (e) { context.warn('confirmação não enviada: ' + e.message); }
      }

      lista.push(agora); recentes.set(ip, lista);
      context.log(`currículo recebido: ${blob}`);
      return resp(200, { ok: true });
    } catch (e) {
      context.error('falha no envio: ' + (e && e.stack || e));
      return resp(500, { erro: 'Não foi possível enviar agora. Tente novamente em alguns minutos ou escreva para rh@isolev.com.br.' });
    }
  }
});

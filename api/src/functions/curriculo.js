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

const fs = require('fs');
const path = require('path');
const LOGO = fs.readFileSync(path.join(__dirname, '..', 'assets', 'logo.png')).toString('base64');
const logoAnexo = () => ({ '@odata.type': '#microsoft.graph.fileAttachment', name: 'logo-isolev.png', contentType: 'image/png', contentBytes: LOGO, contentId: 'logo-isolev', isInline: true });

// Layout de e-mail em tabelas (funciona no Outlook, Gmail e celular)
const F = "font-family:'Segoe UI',Helvetica,Arial,sans-serif";
function emailHTML({ preheader, titulo, corpo, rodapeNota }) {
  return `<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="color-scheme" content="light only"><meta name="supported-color-schemes" content="light"><title>${esc(titulo)}</title></head>
<body style="margin:0;padding:0;background:#EFEFEF">
<div style="display:none;max-height:0;overflow:hidden;opacity:0">${esc(preheader)}</div>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#EFEFEF" style="background:#EFEFEF"><tr><td align="center" style="padding:32px 12px">
<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" bgcolor="#FFFFFF" style="width:100%;max-width:600px;background:#FFFFFF">
<tr><td height="4" bgcolor="#E1000F" style="height:4px;line-height:4px;font-size:0;background:#E1000F">&nbsp;</td></tr>
<tr><td style="padding:32px 40px 8px"><img src="cid:logo-isolev" width="150" alt="Grupo ISOLEV" style="display:block;width:150px;height:auto;border:0"></td></tr>
<tr><td style="padding:24px 40px 8px;${F}"><h1 style="margin:0;font-size:26px;line-height:1.25;font-weight:700;color:#141414">${titulo}</h1></td></tr>
<tr><td style="padding:8px 40px 36px;${F};font-size:15px;line-height:1.7;color:#3A3A3A">${corpo}</td></tr>
<tr><td style="padding:0 40px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td height="1" bgcolor="#E6E6E6" style="height:1px;line-height:1px;font-size:0">&nbsp;</td></tr></table></td></tr>
<tr><td style="padding:22px 40px 30px;${F};font-size:12px;line-height:1.7;color:#8E8E8E">
<strong style="color:#141414">Grupo ISOLEV</strong> · Ar condicionado e ventilação desde 1962<br>
Av. Dilermando Reis, 160 · São Paulo/SP · (11) 5614-8877 · <a href="https://www.isolev.com.br" style="color:#E1000F;text-decoration:none">isolev.com.br</a>${rodapeNota ? `<br><br>${rodapeNota}` : ''}
</td></tr>
</table>
</td></tr></table>
</body></html>`;
}
const ficha = linhas => `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#F6F6F6" style="background:#F6F6F6;border-left:3px solid #E1000F;margin:6px 0 4px">` +
  linhas.filter(l => l[1]).map(([k, v], i) => `<tr><td style="padding:${i ? 4 : 16}px 20px ${i === linhas.filter(l => l[1]).length - 1 ? 16 : 4}px;${F};font-size:13px;color:#8E8E8E;width:130px;vertical-align:top">${k}</td><td style="padding:${i ? 4 : 16}px 20px ${i === linhas.filter(l => l[1]).length - 1 ? 16 : 4}px 0;${F};font-size:14px;color:#141414;vertical-align:top">${v}</td></tr>`).join('') + `</table>`;
const passo = (n, t) => `<tr><td style="padding:6px 14px 6px 0;${F};font-size:15px;font-weight:700;color:#E1000F;vertical-align:top;width:28px">${n}</td><td style="padding:6px 0;${F};font-size:15px;line-height:1.6;color:#3A3A3A">${t}</td></tr>`;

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
      const dataBR = dt.toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo', dateStyle: 'short', timeStyle: 'short' });
      const stamp = dt.toISOString().replace(/[-:]/g, '').replace('T', '-').slice(0, 15);
      const nomeArq = `curriculo-${slug(d.nome)}.${ext}`;
      const blob = `${dt.getUTCFullYear()}/${String(dt.getUTCMonth() + 1).padStart(2, '0')}/${stamp}_${slug(d.nome)}_${Math.random().toString(36).slice(2, 8)}.${ext}`;

      await guardar(blob, buf, tipo.mime, { nome: d.nome, email: d.email, telefone: d.telefone, area: d.area, cargo: d.cargo, consentimento: 'sim ' + dt.toISOString() });

      const token = await tokenGraph();
      const link = (u, t) => `<a href="${esc(u)}" style="color:#E1000F;text-decoration:none">${esc(t)}</a>`;
      const tabela = ficha([
        ['Nome', `<strong>${esc(d.nome)}</strong>`], ['E-mail', link('mailto:' + d.email, d.email)],
        ['Telefone', link('tel:' + d.telefone.replace(/[^\d+]/g, ''), d.telefone)], ['Cidade/UF', esc(d.cidade)],
        ['Área', esc(d.area)], ['Cargo pretendido', esc(d.cargo)],
        ['LinkedIn', d.linkedin ? link(d.linkedin, d.linkedin.replace(/^https?:\/\/(www\.)?/, '')) : ''], ['Recebido em', esc(dataBR)]
      ]);
      const sobre = d.mensagem ? `<p style="margin:24px 0 6px;font-size:13px;color:#8E8E8E">Sobre o candidato</p><p style="margin:0;white-space:pre-wrap">${esc(d.mensagem)}</p>` : '';

      await enviar(token, {
        subject: `Currículo — ${d.area} — ${d.nome}`,
        body: { contentType: 'HTML', content: emailHTML({
          preheader: `${d.nome} · ${d.cargo} · ${d.cidade}`,
          titulo: 'Novo currículo pelo site',
          corpo: `<p style="margin:0 0 18px">O currículo está anexado a este e-mail. Para falar com o candidato, é só clicar em <strong>Responder</strong>.</p>${tabela}${sobre}`,
          rodapeNota: `O candidato autorizou o uso dos dados para processos seletivos e a guarda por até 12 meses. Cópia guardada em curriculos/${esc(blob)}.`
        }) },
        toRecipients: [{ emailAddress: { address: process.env.MAIL_RH } }],
        replyTo: [{ emailAddress: { address: d.email, name: d.nome } }],
        attachments: [logoAnexo(), { '@odata.type': '#microsoft.graph.fileAttachment', name: nomeArq, contentType: tipo.mime, contentBytes: buf.toString('base64') }]
      });

      if (process.env.CV_CONFIRMACAO !== '0') {
        try {
          const primeiro = esc(d.nome.split(' ')[0]);
          await enviar(token, {
            subject: 'Recebemos o seu currículo — Grupo ISOLEV',
            body: { contentType: 'HTML', content: emailHTML({
              preheader: 'Obrigado pelo interesse em fazer parte do Grupo ISOLEV.',
              titulo: `Olá, ${primeiro}! Recebemos o seu currículo.`,
              corpo: `<p style="margin:0 0 20px">Obrigado pelo interesse em fazer parte do Grupo ISOLEV. Estes são os dados que recebemos:</p>` +
                ficha([['Área', esc(d.area)], ['Cargo pretendido', esc(d.cargo)], ['Arquivo', esc(arq.name)], ['Enviado em', esc(dataBR)]]) +
                `<p style="margin:28px 0 8px;font-size:13px;font-weight:700;letter-spacing:1.5px;color:#141414">PRÓXIMOS PASSOS</p>
<table role="presentation" cellpadding="0" cellspacing="0" border="0">${passo('01', 'Nossa equipe de Recursos Humanos analisa o seu perfil.')}${passo('02', 'Se houver uma vaga compatível, entramos em contato pelo telefone ou e-mail informados.')}${passo('03', 'Seu currículo fica guardado por até 12 meses para novas oportunidades.')}</table>
<p style="margin:26px 0 0">Enquanto isso, conheça algumas das nossas obras em <a href="https://www.isolev.com.br" style="color:#E1000F;text-decoration:none;font-weight:600">isolev.com.br</a>.</p>`,
              rodapeNota: 'Esta é uma mensagem automática, por favor não responda. Para corrigir ou excluir seus dados, escreva para <a href="mailto:rh@isolev.com.br" style="color:#8E8E8E">rh@isolev.com.br</a>.'
            }) },
            toRecipients: [{ emailAddress: { address: d.email, name: d.nome } }],
            attachments: [logoAnexo()]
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

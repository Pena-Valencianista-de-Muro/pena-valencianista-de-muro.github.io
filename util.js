// Funciones puras (sin acceso a red ni al DOM): IBAN, SEPA, CSV, formatos.

export const ESTADOS = ['Pendiente', 'Cobrado', 'Devuelto', 'Pagado en mano', 'No paga', 'Sin marcar'];
export const CICLO = ['Pendiente', 'Cobrado', 'Devuelto', 'Pagado en mano', 'No paga'];

export function esc(v) {
  return String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

export function limpiarIban(s) {
  return String(s ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

export function ibanValido(s) {
  s = limpiarIban(s);
  if (s.length < 15 || s.length > 34 || !/^[A-Z]{2}[0-9]{2}[A-Z0-9]+$/.test(s)) return false;
  if (s.startsWith('ES') && s.length !== 24) return false;
  const r = s.slice(4) + s.slice(0, 4);
  let resto = 0;
  for (const c of r) {
    const d = /[0-9]/.test(c) ? c : String(c.charCodeAt(0) - 55);
    for (const x of d) resto = (resto * 10 + Number(x)) % 97;
  }
  return resto === 1;
}

export function ibanBonito(s) {
  return limpiarIban(s).replace(/(.{4})/g, '$1 ').trim();
}

export function mascara(s) {
  s = limpiarIban(s);
  return s.length >= 8 ? `${s.slice(0, 4)} ···· ${s.slice(-4)}` : '';
}

export function idAcreedor(cif, sufijo = '000') {
  cif = String(cif ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (cif.length < 8) return '';
  const s = cif + 'ES00';
  let resto = 0;
  for (const c of s) {
    const d = /[0-9]/.test(c) ? c : String(c.charCodeAt(0) - 55);
    for (const x of d) resto = (resto * 10 + Number(x)) % 97;
  }
  return `ES${String(98 - resto).padStart(2, '0')}${sufijo}${cif}`;
}

export const eur = (n) =>
  new Intl.NumberFormat('es-ES', { style: 'currency', currency: 'EUR' }).format(Number(n || 0));

export const fecha = (d) => {
  if (!d) return '';
  const x = new Date(d.length === 10 ? d + 'T12:00:00' : d);
  return x.toLocaleDateString('es-ES');
};
export const fechaHora = (d) => (d ? new Date(d).toLocaleString('es-ES', { dateStyle: 'short', timeStyle: 'short' }) : '');

export function hoyIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function sello() {
  const d = new Date(), p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

// Texto válido para SEPA: sin tildes ni símbolos raros
export function textoSepa(s, max) {
  let o = String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '');
  o = o.replace(/[ªº]/g, (c) => (c === 'ª' ? 'a' : 'o'));
  o = o.replace(/[^A-Za-z0-9/\-?:().,'+ ]/g, ' ').replace(/\s+/g, ' ').trim();
  return o.slice(0, max);
}

const xmlEsc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

// recibos: [{nombre, iban, bic, importe, mandato, firma (YYYY-MM-DD), concepto}]
export function xmlSepa({ nombrePena, ibanPena, bicPena, acreedor, fechaCobro, version, temporada, recibos }) {
  const v08 = version.includes('.08');
  const bicTag = v08 ? 'BICFI' : 'BIC';
  const agente = (bic) =>
    bic && bic.length >= 8
      ? `<FinInstnId><${bicTag}>${xmlEsc(bic)}</${bicTag}></FinInstnId>`
      : '<FinInstnId><Othr><Id>NOTPROVIDED</Id></Othr></FinInstnId>';
  const n = recibos.length;
  const total = recibos.reduce((a, r) => a + Math.round(r.importe * 100), 0) / 100;
  const msgId = 'PENA-' + sello().replace('_', '');
  const ahora = new Date(), p = (x) => String(x).padStart(2, '0');
  const creDtTm = `${hoyIso()}T${p(ahora.getHours())}:${p(ahora.getMinutes())}:${p(ahora.getSeconds())}`;
  const nomP = xmlEsc(textoSepa(nombrePena, 70));
  const acr = xmlEsc(acreedor);
  const tx = recibos.map((r) => {
    const e2e = textoSepa(`${temporada.replace('-', '')}-${r.mandato}`, 35);
    return `<DrctDbtTxInf><PmtId><EndToEndId>${xmlEsc(e2e)}</EndToEndId></PmtId>` +
      `<InstdAmt Ccy="EUR">${r.importe.toFixed(2)}</InstdAmt>` +
      `<DrctDbtTx><MndtRltdInf><MndtId>${xmlEsc(textoSepa(r.mandato, 35))}</MndtId><DtOfSgntr>${r.firma}</DtOfSgntr></MndtRltdInf></DrctDbtTx>` +
      `<DbtrAgt>${agente(r.bic)}</DbtrAgt>` +
      `<Dbtr><Nm>${xmlEsc(textoSepa(r.nombre, 70))}</Nm></Dbtr>` +
      `<DbtrAcct><Id><IBAN>${limpiarIban(r.iban)}</IBAN></Id></DbtrAcct>` +
      `<RmtInf><Ustrd>${xmlEsc(textoSepa(r.concepto, 140))}</Ustrd></RmtInf></DrctDbtTxInf>`;
  }).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>\n` +
    `<Document xmlns="urn:iso:std:iso:20022:tech:xsd:${version}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n` +
    `<CstmrDrctDbtInitn>\n` +
    `<GrpHdr><MsgId>${msgId}</MsgId><CreDtTm>${creDtTm}</CreDtTm><NbOfTxs>${n}</NbOfTxs><CtrlSum>${total.toFixed(2)}</CtrlSum>` +
    `<InitgPty><Nm>${nomP}</Nm><Id><OrgId><Othr><Id>${acr}</Id></Othr></OrgId></Id></InitgPty></GrpHdr>\n` +
    `<PmtInf><PmtInfId>${msgId}-1</PmtInfId><PmtMtd>DD</PmtMtd><BtchBookg>true</BtchBookg>` +
    `<NbOfTxs>${n}</NbOfTxs><CtrlSum>${total.toFixed(2)}</CtrlSum>` +
    `<PmtTpInf><SvcLvl><Cd>SEPA</Cd></SvcLvl><LclInstrm><Cd>CORE</Cd></LclInstrm><SeqTp>RCUR</SeqTp></PmtTpInf>` +
    `<ReqdColltnDt>${fechaCobro}</ReqdColltnDt>` +
    `<Cdtr><Nm>${nomP}</Nm></Cdtr><CdtrAcct><Id><IBAN>${limpiarIban(ibanPena)}</IBAN></Id></CdtrAcct>` +
    `<CdtrAgt>${agente(bicPena)}</CdtrAgt><ChrgBr>SLEV</ChrgBr>` +
    `<CdtrSchmeId><Id><PrvtId><Othr><Id>${acr}</Id><SchmeNm><Prtry>SEPA</Prtry></SchmeNm></Othr></PrvtId></Id></CdtrSchmeId>\n` +
    `${tx}\n</PmtInf>\n</CstmrDrctDbtInitn>\n</Document>\n`;
}

export function csv(filas) {
  const campo = (v) => {
    let s = typeof v === 'number' ? String(v).replace('.', ',') : String(v ?? '');
    if (/[;"\n]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  };
  return '﻿' + filas.map((f) => f.map(campo).join(';')).join('\r\n') + '\r\n';
}

export function urlWhatsapp(tel, texto) {
  let d = String(tel ?? '').replace(/\D/g, '');
  if (d.startsWith('00')) d = d.slice(2);
  if (d.length === 9) d = '34' + d;
  if (d.length < 11) return '';
  return `https://wa.me/${d}?text=${encodeURIComponent(texto)}`;
}

export function siguienteTemporada(t) {
  const a = Number(String(t).slice(-4));
  return `${a}-${a + 1}`;
}

export const nombrePila = (n) => {
  const p = String(n || '').trim().split(/\s+/)[0] || '';
  return p.charAt(0) + p.slice(1).toLowerCase();
};

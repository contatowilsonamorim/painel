/* Propostas: WhatsApp do cliente, dados vindos do Atendimento e botão "Enviar via WhatsApp" (proposta e Ordem de Serviço).
   Carregado pelo painel junto com a ferramenta Propostas (o arquivo da ferramenta no Drive não muda). */
(function () {
  const q = s => document.querySelector(s);
  const resp = q('#resp'); if (!resp || q('#zap')) return;

  // 1. Campo WhatsApp do cliente (guardado junto com a proposta nos Recentes)
  const lb = document.createElement('label');
  lb.innerHTML = 'WhatsApp do cliente <small>opcional, para enviar o PDF</small><input type="tel" id="zap" placeholder="Ex.: 66 99999-9999" autocomplete="off">';
  resp.closest('label').after(lb);
  try { CAMPOS.push('zap'); } catch (e) {}

  // 2. Dados vindos do Atendimento (Hub > Atendimento > Proposta)
  try {
    const arg = String(parent.location.hash).split('/')[2];
    if (arg) {
      const d = JSON.parse(decodeURIComponent(arg));
      ['cliente', 'local', 'resp', 'zap'].forEach(k => { if (d[k] && q('#' + k) && !q('#' + k).value) q('#' + k).value = d[k]; });
      try { parent.history.replaceState(null, '', '#/propostas'); } catch (e) {}
    }
  } catch (e) {}

  // Resumo legível (serviços e peças) guardado com cada proposta: o Atendimento mostra o que foi aprovado.
  const resumoDe = e => { const c = (typeof CAT !== 'undefined' && CAT[e.m === 'emp' ? 'emp' : 'min']) || [];
    return (e.c || []).filter(i => c[i]).map(i => ({ nome: c[i][0], pecas: e.pc && e.pc[i] ? e.pc[i].filter(x => x[1]).map(x => x[0]) : (c[i][3] || []) }))
      .concat((e.x || []).filter(x => x[0]).map(x => ({ nome: x[0], pecas: x[1] ? [x[1]] : [] }))); };
  const gerarBt = q('#gerar');
  if (gerarBt) gerarBt.addEventListener('click', () => setTimeout(() => { try {
    if (!REC.length || REC[0].e.resumo) return;
    REC.forEach(r => { if (!r.e.resumo) r.e.resumo = resumoDe(r.e); });
    papi('kvGravar', { k: 'propostas', v: JSON.stringify(REC) }).catch(() => {});
  } catch (e) {} }, 2500));

  // 3. Botão Enviar via WhatsApp na prévia
  const pdf = q('#pdf'); if (!pdf) return;
  const bt = document.createElement('button');
  bt.className = 'btn s'; bt.id = 'wpp'; bt.textContent = 'Enviar via WhatsApp';
  bt.style.cssText = 'background:#1FA855;border-color:#1FA855;color:#fff';
  pdf.after(bt);

  const carregar = src => new Promise((ok, erro) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => erro(new Error('Sem internet para gerar o PDF.')); document.head.appendChild(s); });
  let libs = null;
  const prontas = () => libs || (libs = Promise.all([
    window.html2canvas ? 1 : carregar('https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js'),
    window.jspdf ? 1 : carregar('https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js')
  ]));

  async function gerarPDF() {
    await prontas();
    const doc = q('#doc').contentDocument;
    try { await doc.fonts.ready; } catch (e) {}
    await new Promise(r => setTimeout(r, 600));
    const pags = [...doc.querySelectorAll('.page')];
    if (!pags.length) throw new Error('A prévia ainda está carregando. Tente de novo.');
    const W = 210, H = 376, pdf = new jspdf.jsPDF({ unit: 'mm', format: [W, H], compress: true });
    for (let i = 0; i < pags.length; i++) {
      const p = pags[i], r = p.getBoundingClientRect(), k = W / r.width;
      const cv = await html2canvas(p, { scale: 2, useCORS: true, backgroundColor: '#ffffff', logging: false, windowWidth: doc.documentElement.scrollWidth });
      if (i) pdf.addPage([W, H]);
      pdf.addImage(cv.toDataURL('image/jpeg', 0.88), 'JPEG', 0, 0, W, H);
      p.querySelectorAll('a[href]').forEach(a => {
        const b = a.getBoundingClientRect();
        if (b.width && /^(https?:|mailto:|tel:)/.test(a.href)) pdf.link((b.left - r.left) * k, (b.top - r.top) * k, b.width * k, b.height * k, { url: a.href });
      });
    }
    return pdf.output('blob');
  }

  const so = s => String(s || '').replace(/\D/g, '');
  bt.onclick = async () => {
    const os = VENDO !== 'p', cli = (ATUAL && ATUAL.cliente) || q('#cliente').value.trim() || 'Cliente';
    const pessoa = (q('#resp').value.trim() || cli).split(' ')[0];
    // Nome do arquivo só com letras sem acento: WhatsApp e Windows trocam "ç" e acentos por símbolos estranhos.
    const limpo = t => String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9 .-]/g, '').replace(/\s+/g, ' ').trim();
    const nomeArq = (os ? 'Ordem de Servico - ' : 'Proposta - ') + (limpo(cli) || 'Cliente') + '.pdf';
    const texto = os
      ? 'Olá, ' + pessoa + '! Segue a Ordem de Serviço para a sua autorização. No próprio documento há o botão para autorizar pelo WhatsApp.'
      : 'Olá, ' + pessoa + '! Segue a proposta da Wilson Amorim | Comunicação Estratégica. Fico à disposição para qualquer dúvida.';
    const t0 = bt.textContent; bt.disabled = true; bt.textContent = 'Gerando PDF…';
    try {
      const arq = new File([await gerarPDF()], nomeArq, { type: 'application/pdf' });
      if (navigator.canShare && navigator.canShare({ files: [arq] })) {
        try { await navigator.share({ files: [arq], text: texto, title: nomeArq }); return; } catch (e) { if (e.name === 'AbortError') return; }
      }
      // Sem compartilhamento de arquivo: baixa o PDF e abre a conversa com a mensagem pronta.
      const u = URL.createObjectURL(arq), a = document.createElement('a');
      a.href = u; a.download = nomeArq; document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(u), 60000);
      let n = so(q('#zap').value); if (n && n.length <= 11) n = '55' + n;
      window.open('https://wa.me/' + n + '?text=' + encodeURIComponent(texto + '\n\n(PDF anexado: ' + nomeArq + ')'), '_blank');
      alert('O PDF foi baixado. Na conversa que abriu, anexe o arquivo "' + nomeArq + '" e envie.');
    } catch (e) { alert(e.message || 'Não consegui gerar o PDF.'); }
    finally { bt.disabled = false; bt.textContent = t0; }
  };
})();

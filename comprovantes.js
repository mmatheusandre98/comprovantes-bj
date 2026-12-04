/* Comprovantes BJ - botao do SharePoint
   Copia os PDFs "Comprovante" de uma pasta de origem para a pasta onde esta a Guia correspondente,
   procurando em todas as secretarias de: Por Processo Judicial / <SECRETARIA> / <pasta do processo> / ...
   - A Guia tem o mesmo nome do comprovante, trocando "Comprovante" por "Guia":
       NOME - NUMERO (MM AAAA - R$ total) MM AAAA - R$ parcela - Comprovante.pdf
       NOME - NUMERO (MM AAAA - R$ total) MM AAAA - R$ parcela - Guia.pdf
   - Para achar rapido: primeiro acha as pastas de processo com o mesmo NUMERO (em todas as secretarias),
     depois procura a Guia dentro delas. Se nao achar assim, usa a busca do SharePoint.
   - So copia (o arquivo continua na origem). Nunca move, apaga, cria pastas ou substitui.
   - Se o comprovante ja existe ao lado da Guia: nao copia de novo.
   - Se nao achar a Guia, ou achar em mais de um lugar: so avisa (ou deixa escolher). */
(function () {
  var HOST = 'rioprevidenciarjgovbr.sharepoint.com';
  var DEST_SITE = '/sites/RPPag';
  var DEST_NOME = 'Por Processo Judicial';
  var DEST_BASE = DEST_SITE + '/Shared Documents/Jurídico/Relatório 821/Controle/' + DEST_NOME; /* se nao existir, o botao procura a pasta sozinho */
  var PROFUNDIDADE = 3; /* niveis de subpasta olhados dentro da pasta do processo */
  if (location.hostname !== HOST) {
    alert('Abra o SharePoint RP Pag (' + HOST + '), com seu login, e clique no botão de novo.');
    return;
  }
  if (document.getElementById('cbj_overlay')) return;

  var css = '#cbj_overlay{position:fixed;inset:0;z-index:2147483000;background:rgba(0,0,0,.45);font:13px Segoe UI,Arial,sans-serif;color:#222;display:flex;align-items:center;justify-content:center}' +
    '#cbj_box{background:#fff;border-radius:8px;width:1000px;max-width:96vw;max-height:92vh;display:flex;flex-direction:column;box-shadow:0 8px 30px rgba(0,0,0,.4);overflow:hidden}' +
    '#cbj_head{padding:12px 14px;background:#0b5cad;color:#fff;display:flex;align-items:center}' +
    '#cbj_head b{flex:1;font-size:15px}' +
    '#cbj_head button{background:#fff;color:#0b5cad;border:0;border-radius:4px;padding:4px 10px;cursor:pointer}' +
    '#cbj_body{padding:14px;overflow:auto;flex:1}' +
    '.cbj_lin{display:flex;gap:8px;align-items:center;margin-bottom:10px}' +
    '.cbj_lin label{width:130px;font-weight:600;flex:none}' +
    '.cbj_lin input{flex:1;padding:6px 8px;border:1px solid #b9c6d6;border-radius:4px;font:inherit;min-width:0}' +
    '.cbj_lin button{padding:6px 12px;border-radius:4px;border:1px solid #0b5cad;background:#fff;color:#0b5cad;cursor:pointer}' +
    '#cbj_info{color:#5f6b7a;margin:4px 0 8px}' +
    '#cbj_tab{width:100%;border-collapse:collapse;margin-top:6px}' +
    '#cbj_tab th{text-align:left;background:#f4f7fb;padding:6px 4px;border-bottom:1px solid #d9e3ef}' +
    '#cbj_tab td{border-bottom:1px solid #eee;padding:6px 4px;vertical-align:top}' +
    '#cbj_tab td select{max-width:420px}' +
    '#cbj_tab .sec{white-space:nowrap;font-weight:600}' +
    '.cbj_det{color:#444;font-size:12px;margin-top:4px;white-space:pre-wrap;background:#fff8e1;border-radius:4px;padding:4px 6px}' +
    '.cbj_ok{color:#107c10}.cbj_av{color:#a4262c}.cbj_pu{color:#8a6d00}' +
    '#cbj_foot{padding:10px 14px;border-top:1px solid #eee;display:flex;gap:8px;justify-content:flex-end;align-items:center}' +
    '#cbj_foot span{flex:1;color:#5f6b7a}' +
    '#cbj_foot button{padding:7px 14px;border-radius:4px;border:1px solid #0b5cad;background:#0b5cad;color:#fff;cursor:pointer}' +
    '#cbj_foot button:disabled{opacity:.5;cursor:default}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var ov = document.createElement('div'); ov.id = 'cbj_overlay';
  ov.innerHTML = '<div id="cbj_box"><div id="cbj_head"><b>Copiar comprovantes para a pasta da Guia</b><button id="cbj_fechar">Fechar</button></div>' +
    '<div id="cbj_body">' +
    '<div class="cbj_lin"><label for="cbj_origem">Pasta de origem</label><input id="cbj_origem" placeholder="Abra a pasta dos comprovantes no SharePoint antes de clicar no botão, ou cole aqui o link dela"><button id="cbj_ler">Ler pasta</button></div>' +
    '<div id="cbj_info"></div>' +
    '<table id="cbj_tab"></table></div>' +
    '<div id="cbj_foot"><span id="cbj_resumo"></span><button id="cbj_copiar" disabled>Copiar</button></div></div>';
  document.body.appendChild(ov);
  var $ = function (id) { return document.getElementById(id); };
  var itens = [], pastasProc = null, rodando = false, procurando = false, baseDest = DEST_BASE;
  $('cbj_fechar').onclick = function () {
    if (rodando && !confirm('Ainda está copiando. Fechar mesmo assim?')) return;
    ov.remove(); st.remove();
  };
  function info(t) { $('cbj_info').textContent = t; }

  /* ---------- texto ---------- */
  function norm(s) { return (s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }
  function digitos(s) { return (s || '').replace(/\D/g, ''); }
  /* "NOME - NUMERO (..." -> numero do processo */
  function numeroDe(arq) {
    var m = /^(.+?)\s+-\s+([^\s(]*\d[^\s(]*)\s*\(/.exec(arq);
    return m ? m[2].trim() : '';
  }
  function ehComprovante(arq) { return /comprovante/i.test(arq) && /\.pdf$/i.test(arq); }
  /* nome do arquivo sem o tipo: tira "Comprovante"/"Guia", a extensao, espacos e pontuacao, para comparar os dois */
  function chave(arq) { return norm(arq.replace(/\.pdf$/i, '').replace(/\bcomprovantes?\b|\bguia\b/ig, ' ')).replace(/[^A-Z0-9]/g, ''); }
  function ehGuia(arq) { return /\bguia\b/i.test(arq); }

  /* ---------- caminhos ---------- */
  function siteDe(p) { var m = /^\/(sites|teams)\/[^/]+/i.exec(p); return m ? m[0] : ''; }
  function pastaDaPagina(txt) {
    txt = (txt || '').trim();
    if (!txt) return '';
    var u;
    try { u = new URL(txt, location.origin); } catch (e) { return txt.charAt(0) === '/' ? txt : ''; }
    if (u.hostname !== HOST) return '';
    var id = u.searchParams.get('id') || u.searchParams.get('RootFolder');
    if (id) return id;
    if (/\/:[a-z]:\//i.test(u.pathname)) return ''; /* link de compartilhamento: nao da para ler */
    var p = decodeURIComponent(u.pathname);
    if (/\.aspx$/i.test(p)) return '';
    return p.replace(/\/$/, '');
  }
  function linkPasta(p) {
    var site = siteDe(p);
    var lib = p.slice(site.length + 1).split('/')[0];
    return location.origin + encodeURI(site + '/' + lib) + '/Forms/AllItems.aspx?id=' + encodeURIComponent(p);
  }
  function secretariaDe(p) { return p.slice(baseDest.length + 1).split('/')[0]; }
  function curto(p) { return p.slice(baseDest.length + 1).split('/').join(' › '); }

  /* ---------- API do SharePoint (usa o login que ja esta aberto) ---------- */
  function q(p) { return encodeURIComponent(p.replace(/'/g, "''")); }
  /* o caminho vai como parametro (@p) no fim da URL: caminhos longos estouram o limite do SharePoint se ficarem no meio */
  function api(tipo, p, resto, params) {
    return siteDe(p) + '/_api/web/GetFolderByServerRelativePath(decodedurl=@p)'.replace('Folder', tipo) + resto + "?@p='" + q(p) + "'" + (params ? '&' + params : '');
  }
  async function getJson(url) {
    var r = await fetch(url, { headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'include' });
    if (r.status === 404) return null;
    if (!r.ok) throw new Error('erro ' + r.status + ' ao ler o SharePoint');
    return r.json();
  }
  var cache = {};
  async function listar(pasta, tipo) { /* tipo: Files ou Folders */
    var k = tipo + '|' + pasta;
    if (cache[k]) return cache[k];
    var j = await getJson(api('Folder', pasta, '/' + tipo, '$select=Name,ServerRelativeUrl&$top=5000'));
    return (cache[k] = j ? j.value : null);
  }
  async function existeArquivo(p) {
    var j = await getJson(api('File', p, '', '$select=Exists'));
    return !!(j && j.Exists);
  }
  var digests = {};
  async function digestDe(site) {
    if (digests[site]) return digests[site];
    var r = await fetch(site + '/_api/contextinfo', { method: 'POST', headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'include' });
    if (!r.ok) throw new Error('não consegui falar com o SharePoint (erro ' + r.status + ')');
    return (digests[site] = (await r.json()).FormDigestValue);
  }
  async function baixar(p) {
    var r = await fetch(api('File', p, '/$value'), { credentials: 'include' });
    if (!r.ok) throw new Error('erro ' + r.status + ' ao ler o comprovante');
    return r.arrayBuffer();
  }
  async function enviar(pasta, nome, dados) {
    var site = siteDe(pasta);
    var url = api('Folder', pasta, '/Files/AddUsingPath(decodedurl=@n,overwrite=false)', "@n='" + q(nome) + "'");
    var r = await fetch(url, { method: 'POST', credentials: 'include', headers: { Accept: 'application/json;odata=nometadata', 'X-RequestDigest': await digestDe(site) }, body: dados });
    if (!r.ok) throw new Error('erro ' + r.status + ' ao copiar');
  }
  async function buscar(texto, pasta) { /* busca do SharePoint: devolve caminhos (server relative) */
    var kql = texto + ' path:"' + location.origin + encodeURI(pasta) + '"';
    var j = await getJson(DEST_SITE + "/_api/search/query?querytext='" + encodeURIComponent(kql.replace(/'/g, "''")) + "'&selectproperties='Path'&rowlimit=50&trimduplicates=false");
    var linhas = j && j.PrimaryQueryResult ? j.PrimaryQueryResult.RelevantResults.Table.Rows : [];
    return linhas.map(function (l) {
      var p = ''; l.Cells.forEach(function (c) { if (c.Key === 'Path') p = c.Value; });
      try { return decodeURIComponent(new URL(p).pathname); } catch (e) { return ''; }
    }).filter(Boolean);
  }
  async function existePasta(p) {
    var j = await getJson(api('Folder', p, '', '$select=Exists'));
    return !!(j && j.Exists);
  }
  async function acharBase() {
    if (await existePasta(DEST_BASE)) return DEST_BASE;
    var achados = await buscar('"' + DEST_NOME + '" IsContainer:true', DEST_SITE);
    for (var i = 0; i < achados.length; i++) if (achados[i].split('/').pop() === DEST_NOME) return achados[i];
    throw new Error('não achei a pasta "' + DEST_NOME + '" no RP Pag');
  }

  /* ---------- todas as pastas de processo de todas as secretarias ---------- */
  async function carregarPastas() {
    if (pastasProc) return pastasProc;
    baseDest = await acharBase();
    var secs = ((await listar(baseDest, 'Folders')) || []).filter(function (f) { return f.Name !== 'Forms'; });
    if (!secs.length) throw new Error('não achei as pastas das secretarias em "' + DEST_NOME + '"');
    var todas = [];
    for (var i = 0; i < secs.length; i++) {
      info('Lendo as pastas das secretarias... ' + secs[i].Name + ' (' + (i + 1) + ' de ' + secs.length + ')');
      ((await listar(secs[i].ServerRelativeUrl, 'Folders')) || []).forEach(function (f) { todas.push(f); });
    }
    return (pastasProc = todas);
  }
  function pastasDoNumero(num) {
    if (!num) return [];
    var n = norm(num), dig = digitos(num);
    var c = pastasProc.filter(function (f) { return norm(f.Name).indexOf(n) >= 0; });
    if (!c.length && dig.length >= 10) c = pastasProc.filter(function (f) { return digitos(f.Name).indexOf(dig) >= 0; });
    return c;
  }
  /* parcela do nome: "...) MM AAAA - R$ 1.234,56 - ..." -> "MMAAAA123456" */
  function parcela(arq) {
    var m = /\)\s*-?\s*(\d{2})\s+(\d{4})\s*-\s*R\$\s*([\d.]+,\d{2})/i.exec(arq);
    return m ? m[1] + m[2] + digitos(m[3]) : '';
  }
  function parcelaTexto(arq) {
    var m = /\)\s*-?\s*(\d{2})\s+(\d{4})\s*-\s*R\$\s*([\d.]+,\d{2})/i.exec(arq);
    return m ? m[1] + '/' + m[2] + ' de R$ ' + m[3] : '';
  }
  /* lista todas as Guias dentro de uma pasta (e subpastas) */
  async function guiasEm(pasta, nivel) {
    var lista = [];
    ((await listar(pasta, 'Files')) || []).forEach(function (a) { if (ehGuia(a.Name)) lista.push({ pasta: pasta, nome: a.Name }); });
    var subs = [];
    if (nivel < PROFUNDIDADE) {
      subs = ((await listar(pasta, 'Folders')) || []).filter(function (f) { return f.Name !== 'Forms'; });
      for (var i = 0; i < subs.length; i++) lista = lista.concat(await guiasEm(subs[i].ServerRelativeUrl, nivel + 1));
    }
    return lista;
  }
  /* pastas onde da para colocar o comprovante se a Guia nao for achada: a do processo e as subpastas dela */
  async function pastasPossiveis(proc) {
    var subs = ((await listar(proc, 'Folders')) || []).filter(function (f) { return f.Name !== 'Forms'; });
    subs.sort(function (a, b) { return b.Name.localeCompare(a.Name, 'pt-BR'); }); /* 2026 antes de 2025 */
    return subs.map(function (f) { return f.ServerRelativeUrl; }).concat([proc]);
  }
  function unicos(l) { return l.filter(function (p, i) { return l.indexOf(p) === i; }); }
  async function localizar(it) {
    var k = chave(it.arq.Name), parc = parcela(it.arq.Name);
    var procs = pastasDoNumero(it.num);
    var guias = [];
    for (var i = 0; i < procs.length && i < 10; i++) guias = guias.concat(await guiasEm(procs[i].ServerRelativeUrl, 0));
    var exatas = guias.filter(function (g) { return chave(g.nome) === k; });
    if (!exatas.length && !procs.length) { /* plano B: busca do SharePoint pelo nome da Guia */
      var nomeGuia = it.arq.Name.replace(/\bcomprovante\b/i, 'Guia').replace(/\.pdf$/i, '');
      var achados = await buscar('filename:"' + nomeGuia.replace(/"/g, '') + '"', baseDest);
      achados.forEach(function (p) {
        var nome = p.split('/').pop();
        if (ehGuia(nome) && chave(nome) === k) exatas.push({ pasta: p.slice(0, p.length - nome.length - 1), nome: nome });
      });
    }
    /* nome um pouco diferente: mesmo processo e mesma parcela (mes/ano e valor) */
    var parecidas = exatas.length || !parc ? [] : guias.filter(function (g) { return parcela(g.nome) === parc; });
    it.procs = procs; it.guiaParecida = ''; it.detalhe = '';
    var locais;
    if (exatas.length) {
      locais = unicos(exatas.map(function (g) { return g.pasta; }));
      it.cands = locais;
      if (locais.length === 1) { it.escolha = locais[0]; it.status = ''; it.classe = ''; }
      else { it.escolha = ''; it.status = 'A Guia com esse nome está em ' + locais.length + ' pastas. Escolha a certa na lista.'; it.classe = 'cbj_pu'; }
    } else if (parecidas.length) {
      locais = unicos(parecidas.map(function (g) { return g.pasta; }));
      it.cands = locais;
      it.guiaParecida = parecidas[0].nome;
      it.escolha = locais.length === 1 ? locais[0] : '';
      it.status = 'Não há Guia com o nome exato, mas achei uma Guia da mesma parcela (' + parcelaTexto(it.arq.Name) + ') com o nome um pouco diferente:';
      it.detalhe = parecidas.map(function (g) { return g.nome; }).join('\n');
      it.classe = 'cbj_pu';
    } else if (procs.length) {
      var opc = [];
      for (var j = 0; j < procs.length && j < 10; j++) opc = opc.concat(await pastasPossiveis(procs[j].ServerRelativeUrl));
      it.cands = unicos(opc); it.escolha = '';
      it.status = 'Achei a pasta do processo, mas a Guia ' + (parc ? 'da parcela ' + parcelaTexto(it.arq.Name) + ' ' : '') + 'não está nela' +
        (guias.length ? ' (a pasta tem ' + guias.length + (guias.length === 1 ? ' Guia' : ' Guias') + ' de outras parcelas)' : ' (não tem nenhuma Guia lá)') +
        '. Talvez a Guia ainda não tenha sido salva. Se quiser copiar mesmo assim, escolha a pasta na lista; se não, deixe "não copiar".';
      if (guias.length) it.detalhe = 'Guias que estão na pasta do processo:\n' + guias.slice(0, 4).map(function (g) { return g.nome; }).join('\n') + (guias.length > 4 ? '\n(e mais ' + (guias.length - 4) + ')' : '');
      it.classe = 'cbj_pu';
    } else { it.cands = []; it.escolha = ''; it.status = 'Não achei a Guia nem a pasta deste processo em nenhuma secretaria'; it.classe = 'cbj_av'; }
  }

  function desenhar() {
    var t = $('cbj_tab'); t.innerHTML = '';
    if (!itens.length) { $('cbj_resumo').textContent = ''; $('cbj_copiar').disabled = true; $('cbj_copiar').textContent = 'Copiar'; return; }
    var h = t.createTHead().insertRow();
    ['Comprovante', 'Secretaria', 'Pasta da Guia', 'Situação'].forEach(function (x) { var th = document.createElement('th'); th.textContent = x; h.appendChild(th); });
    var b = t.createTBody();
    itens.forEach(function (it) {
      var tr = b.insertRow();
      tr.insertCell().textContent = it.arq.Name;
      var cs = tr.insertCell(); cs.className = 'sec'; cs.textContent = it.escolha ? secretariaDe(it.escolha) : '';
      var cd = tr.insertCell();
      if (!it.feito && it.cands && it.cands.length && (it.cands.length > 1 || !it.escolha || it.classe === 'cbj_pu')) {
        var s = document.createElement('select');
        s.innerHTML = '<option value="">(não copiar)</option>';
        it.cands.forEach(function (p) { var o = document.createElement('option'); o.value = p; o.textContent = curto(p); s.appendChild(o); });
        s.value = it.escolha; s.disabled = rodando;
        s.onchange = function () { it.escolha = this.value; desenhar(); };
        cd.appendChild(s);
      } else if (it.escolha) cd.textContent = curto(it.escolha).split(' › ').slice(1).join(' › ');
      else cd.textContent = '—';
      var c = tr.insertCell(); c.className = it.classe;
      if (it.link) { var a = document.createElement('a'); a.href = it.link; a.target = '_blank'; a.textContent = it.status; c.appendChild(a); }
      else c.textContent = it.status || (it.escolha ? 'Pronto para copiar' : '');
      if (!it.feito && it.detalhe) { var d = document.createElement('div'); d.className = 'cbj_det'; d.textContent = it.detalhe; c.appendChild(d); }
    });
    var prontos = itens.filter(function (x) { return x.escolha && !x.feito; }).length;
    var feitos = itens.filter(function (x) { return x.feito; }).length;
    $('cbj_resumo').textContent = itens.length + ' comprovantes · ' + prontos + ' prontos para copiar' + (feitos ? ' · ' + feitos + ' concluídos' : '');
    $('cbj_copiar').textContent = 'Copiar ' + prontos + (prontos === 1 ? ' comprovante' : ' comprovantes');
    $('cbj_copiar').disabled = !prontos || rodando || procurando;
  }

  /* ---------- passos ---------- */
  async function lerOrigem() {
    if (procurando || rodando) return;
    var p = pastaDaPagina($('cbj_origem').value);
    itens = []; desenhar();
    if (!p) { info('Não entendi a pasta de origem. Abra a pasta dos comprovantes no SharePoint e clique no botão de novo, ou cole o link que aparece na barra de endereço quando a pasta está aberta.'); return; }
    procurando = true;
    try {
      info('Lendo a pasta de origem...');
      var arqs = await listar(p, 'Files');
      if (!arqs) { info('Essa pasta de origem não existe ou você não tem acesso: ' + p); return; }
      var comp = arqs.filter(function (a) { return ehComprovante(a.Name); });
      comp.sort(function (a, b) { return a.Name.localeCompare(b.Name, 'pt-BR'); });
      itens = comp.map(function (a) {
        var it = { arq: a, num: numeroDe(a.Name) };
        if (!it.num) { it.status = 'O nome não tem "NOME - NÚMERO DO PROCESSO (", não sei onde procurar a Guia'; it.classe = 'cbj_av'; it.pronto = true; }
        else it.status = 'Na fila para procurar a Guia...';
        return it;
      });
      desenhar();
      var origem = p.split('/').slice(-2).join(' › ') + ': ' + comp.length + ' comprovantes (de ' + arqs.length + ' arquivos; Guias e PDs ficam de fora).';
      await carregarPastas();
      for (var i = 0; i < itens.length; i++) {
        var it = itens[i];
        if (it.pronto) continue;
        info('Procurando as Guias... ' + (i + 1) + ' de ' + itens.length);
        it.status = 'Procurando a Guia...'; desenhar();
        try { await localizar(it); } catch (e) { it.status = 'ERRO: ' + e.message; it.classe = 'cbj_av'; }
        desenhar();
      }
      info('Origem ' + origem + ' Confira a lista e clique em Copiar.');
    } catch (e) { info('ERRO: ' + e.message); }
    finally { procurando = false; desenhar(); }
  }
  $('cbj_ler').onclick = lerOrigem;
  $('cbj_origem').onkeydown = function (e) { if (e.key === 'Enter') lerOrigem(); };

  $('cbj_copiar').onclick = async function () {
    rodando = true; desenhar();
    for (var i = 0; i < itens.length; i++) {
      var it = itens[i];
      if (!it.escolha || it.feito) continue;
      var pasta = it.escolha, nome = it.arq.Name;
      it.status = 'Copiando...'; it.classe = ''; desenhar();
      try {
        if (await existeArquivo(pasta + '/' + nome)) {
          it.feito = true; it.classe = 'cbj_pu'; it.status = 'Já estava na pasta (não copiei de novo)';
        } else {
          await enviar(pasta, nome, await baixar(it.arq.ServerRelativeUrl));
          it.feito = true; it.classe = 'cbj_ok'; it.status = 'Copiado';
        }
        it.link = linkPasta(pasta);
      } catch (e) {
        it.status = 'ERRO: ' + e.message; it.classe = 'cbj_av';
      }
      desenhar();
    }
    rodando = false; desenhar();
  };

  /* ---------- inicio ---------- */
  if (pastaDaPagina(location.href)) { $('cbj_origem').value = location.href; lerOrigem(); }
  else info('Abra a pasta dos comprovantes no SharePoint e clique no botão de novo, ou cole o link da pasta acima.');
})();

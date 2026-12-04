# Comprovantes BJ

Copia os comprovantes de pagamento (PDFs com "Comprovante" no nome) de uma pasta do SharePoint RP Pag para a mesma pasta da Guia correspondente, procurando em todas as secretarias de `Por Processo Judicial`.

Página de instalação e tutorial (GitHub Pages): `index.html`. O botão é montado a partir de `comprovantes.js`.

- `comprovantes.js` – botão "Copiar comprovantes" (roda no SharePoint RP Pag)

Como acha a pasta: a Guia tem o mesmo nome do comprovante, trocando `Comprovante` por `Guia`. O botão lê o número do processo do nome, acha as pastas de processo com esse número em todas as secretarias e procura a Guia dentro delas (até 3 níveis de subpasta). Se não achar, usa a busca do SharePoint. Se a Guia estiver em mais de um lugar, deixa o usuário escolher.

Só copia: nunca move, apaga, cria pastas ou substitui arquivos.

# Dose Certa

App para o funcionário da fazenda calcular a dose do remédio veterinário pelo peso e gravar a aplicação (brinco, fazenda, foto).

- Funciona **sem internet**: depois de aberto uma vez com sinal, fica guardado no celular. As aplicações gravadas sem sinal ficam numa fila e sobem sozinhas para a planilha "Dose Certa" quando o sinal volta.
- A planilha e as fotos continuam no Google Drive (Google Apps Script em `apps-script/Codigo.gs`, função `doPost`).
- Leitura de foto (brinco, rótulo, bula) no próprio celular com Tesseract.js (arquivos em `tesseract/`, licença Apache 2.0).

Ao mudar qualquer arquivo, troque `VERSAO` em `sw.js` para os celulares baixarem a versão nova.

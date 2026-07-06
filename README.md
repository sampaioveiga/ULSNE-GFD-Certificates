# GFD-Certificados
Aplicação para criação de certificados de participação PDF e envio para e-mail do formando

---

## Instruções de utilização


1. REQUISITOS
   - Windows 11 com Microsoft Word instalado (qualquer versao recente do Office).
   - Nao e necessario Python nem qualquer outro ambiente de desenvolvimento.

2. CONFIGURACAO
   - Coloque os ficheiros GFD-Certificados.exe, config.ini e email_body.txt
     na mesma pasta.
   - Abra config.ini num editor de texto (ex: Bloco de Notas) e preencha:
       [smtp] host, port, security, username
       [email] subject  (e opcionalmente from, reply_to)
   - A palavra-passe SMTP nunca e guardada no ficheiro; sera pedida
     em campo mascarado cada vez que iniciar a aplicacao.

3. EXECUCAO
   - Faca duplo-clique em GFD-Certificados.exe.
   - Na janela que abre, selecione o template Word (.docx) e o ficheiro
     de contactos Excel (.xlsx) com os botoes "Procurar...".
   - Introduza a palavra-passe SMTP e ajuste a pausa entre envios se necessario.
   - Para gerar os PDFs sem enviar e-mails, marque a caixa "Modo dry-run".
   - Prima "Enviar". O progresso e os resultados aparecem no painel de log.
   - No fim e apresentado um resumo: total / enviados / falhas.

4. PRIMEIRO ARRANQUE E SMARTSCREEN
   - O Windows pode mostrar um aviso SmartScreen ("PC protegido").
   - Clique em "Mais informacoes" e depois em "Executar mesmo assim".
   - Este aviso aparece apenas na primeira execucao ou apos atualizacao do .exe.
   - O arranque inicial pode demorar 2-4 segundos (descompressao para %TEMP%).

5. RESULTADOS
   - Os PDFs gerados ficam em Output/ (relativa ao .exe).
   - O log de cada execucao fica em Output/_log/run-AAAAMMDD-HHMMSS.log.

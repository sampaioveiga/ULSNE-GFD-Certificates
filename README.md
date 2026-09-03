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

---

## GFD-Envio-Certificados (envio de PDFs já prontos)

Ferramenta separada (GFD-Envio-Certificados.exe) para quando os certificados PDF
já existem (gerados fora da aplicação) e só é preciso enviá-los aos formandos.

1. CONFIGURACAO
   - Coloque GFD-Envio-Certificados.exe na mesma pasta do config.ini e do
     email_body.txt (os mesmos ficheiros usados pelo GFD-Certificados.exe).

2. EXECUCAO
   - Faca duplo-clique em GFD-Envio-Certificados.exe.
   - Selecione o ficheiro de contactos Excel (.xlsx) em "Contactos".
   - Selecione todos os ficheiros PDF dos certificados em "Certificados PDF"
     (pode selecionar vários de uma vez no dialogo).
   - Introduza a palavra-passe SMTP e ajuste a pausa entre envios se necessario.
   - Para validar o emparelhamento sem enviar e-mails, marque "Modo dry-run".
   - Prima "Enviar".

3. EMPARELHAMENTO PDF <-> CONTACTO
   - Os PDFs sao ordenados alfabeticamente pelo nome do ficheiro e associados
     por ordem as linhas do Excel: 1o PDF -> 1a linha, 2o PDF -> 2a linha, etc.
   - Antes de qualquer envio e mostrada uma tabela de confirmacao com o
     emparelhamento completo (numero, ficheiro PDF, nome, e-mail). Reveja-a
     com atencao e so confirme se todas as linhas estiverem corretas.
   - O numero de PDFs selecionados tem de ser igual ao numero de contactos
     validos no Excel; caso contrario o envio e bloqueado com uma mensagem
     de erro.
   - Cada e-mail e enviado com o PDF anexado com o seu nome de ficheiro
     original (sem renomear).

4. PRIMEIRO ARRANQUE E SMARTSCREEN
   - Aplica-se o mesmo aviso do Windows SmartScreen descrito acima para o
     GFD-Certificados.exe (ponto 4 da secção anterior).

5. RESULTADOS
   - O log de cada execucao fica em Output/_log/envio-AAAAMMDD-HHMMSS.log
     (mesma pasta Output/ usada pelo GFD-Certificados.exe).

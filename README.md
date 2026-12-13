# NFS-e no Emissor Nacional — emissão local com IA, sem expor dados de clientes

Automação em Python + Playwright que preenche a NFS-e no [Emissor Nacional](https://www.nfse.gov.br/EmissorNacional) a partir de uma planilha, para no ponto de conferência e só emite com o seu "Sim". Depois, envia o PDF ao cliente por e-mail com uma conferência anti-troca.

Inclui uma **skill para Claude** (e um agente para o Claude Code) que ajuda a operar e manter o programa **sem que a IA jamais veja dados de clientes**.

> Pensado para profissionais e clínicas que emitem nota para pessoa física (exemplo incluído: psicologia no Simples Nacional), mas os códigos fiscais são configuráveis.

## Privacidade por design

- **Tudo roda no seu computador.** A planilha e os PDFs são lidos localmente. Os dados do cliente só vão para o `nfse.gov.br` e para o servidor de e-mail que você configurar.
- **A IA nunca toca nos dados.** A skill proíbe ler a planilha, os PDFs, a pasta de notas e a tela durante o preenchimento. Os programas devolvem à IA só códigos de status (`ENVIO_OK`, `ENVIO_ERRO: <motivo sem dados>`).
- **Logs sanitizados.** `log()` remove nome, CPF, e-mail e números longos.
- **Diagnóstico sem dados reais.** `Diagnostico.bat` percorre as telas com "Tomador não informado" e valor fictício.
- **Senhas fora do código.** A senha de app do e-mail fica no Gerenciador de Credenciais do Windows. O certificado é escolhido pelo Edge (política `AutoSelectCertificateForUrls`); nada de `.pfx` nem senha em arquivo.
- **Navegador sem porta de rede** (modo `pipe`, padrão): nenhum outro programa do PC consegue se conectar ao navegador logado com o seu certificado.

## Travas de segurança

- `PROIBIDO_CLICAR`: nenhum clique automático atinge botões como "Emitir", "Transmitir" ou "Assinar", exceto o único clique de `emitir_e_baixar()`.
- Emissão só com o **Sim** na janela local "EMITIR A NOTA AGORA?" (padrão = Não) e sem nenhuma pendência na conferência.
- **Captcha é sempre resolvido por você.** O programa nunca automatiza nem contorna captcha.
- PDFs nunca são sobrescritos. Em caso de erro no clique, o aviso manda conferir no portal antes de tentar de novo (evita nota duplicada).
- Envio por e-mail com conferência anti-troca: nome do arquivo × planilha, **CPF do cliente dentro do PDF**, nome completo no PDF, número da NFS-e no arquivo × no PDF, alerta de homônimos. A janela "ENVIAR AGORA?" é sempre exibida.

## Requisitos

- Windows, Python 3.10+ ("Add python.exe to PATH"), Microsoft Edge (ou Chrome/Brave).
- Certificado digital A1 da empresa instalado no Windows.
- Conta de e-mail com senha de app (ex.: Gmail com verificação em 2 etapas), se quiser o envio automático.

## Instalação

1. Baixe esta pasta `src/` para o seu computador.
2. Copie `config.example.json` para `config.json` e preencha: CNPJ, município, códigos fiscais (**confirme com seu contador**), nome da planilha e dados do e-mail.
3. Rode `Instalar.bat` (instala `playwright`, `openpyxl`, `pypdf` e cria o atalho).
4. Rode **uma vez** `Configurar_Certificado.bat` (pede administrador) para o Edge escolher seu certificado só no nfse.gov.br.
5. Se for enviar por e-mail, rode `Configurar_Email.bat` e cole a senha de app.

## Uso

- `Emitir_NF.bat` (ou o atalho "Emitir NFS-e"): escolha o cliente na janela, confira, faça login e confirme.
- `Enviar_NF.bat`: reenvia a última nota.
- `py enviar_nf.py --verificar`: só confere a última nota, sem enviar. `--testar`: testa o login do e-mail.
- `Diagnostico.bat`: mapeia as telas do portal sem dados reais (não emita essa nota).

### Planilha

Colunas obrigatórias: **Nome** e **CPF**. Opcionais: **E-mail**, **Valor**, **Data de competência**, **Descrição**. Os apelidos aceitos para cada coluna ficam em `colunas` no `config.json`.

## Usando com Claude

- `skill/SKILL.md`: instale como skill. Ela orienta a emissão e a manutenção, sempre dentro das regras de privacidade.
- `src/.claude/agents/enviar-nf.md`: agente para o Claude Code que roda só o `enviar_nf.py`.

## Antes de publicar um fork

Rode `python tools/checar_sigilo.py`. Ele procura CPF, CNPJ, e-mails, telefones e caminhos de usuário, além dos termos que você listar em `.sigilo-local.txt` (que nunca vai para o git). Se encontrar algo, sai com erro.

## Aviso

Projeto independente, sem vínculo com a Receita Federal ou o Portal Nacional da NFS-e. O portal muda com frequência: confira cada nota antes de confirmar. Os códigos fiscais de exemplo não são orientação tributária; valide-os com seu contador.

## Licença

[MIT](LICENSE)

## Autor

Desenvolvido por **Daniel Sayon** — [LinkedIn](https://www.linkedin.com/in/growth-manager-daniel-sayon/)
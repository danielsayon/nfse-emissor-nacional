---
name: "nfse-emissor-nacional"
description: "Use quando o usuário pedir para emitir/preencher NFS-e no Emissor Nacional (nfse.gov.br) para um cliente pessoa física; mantém dados de clientes 100% locais."
---

# NFS-e no Emissor Nacional — processo local, privacidade em primeiro lugar

A emissão é feita por um **programa local** (`nf_emissor.py` + Playwright) na pasta do programa. Ele lê a planilha de clientes **no próprio computador**, abre o Emissor Nacional (https://www.nfse.gov.br/EmissorNacional/DPS/Pessoas), preenche as telas Pessoas → Serviço → Valores e para na tela de conferência. Se nada ficou pendente, mostra uma **janela local de confirmação** ("EMITIR A NOTA AGORA?"). **Só com o Sim do usuário** o programa clica em **Emitir NFS-e**, baixa o PDF e salva em `Notas_Salvas/Nome_Sobrenome_NUMERO.pdf`.

## Regras de privacidade (inegociáveis)

Dados de clientes (nome, CPF, e-mail, valores, datas, descrições) **nunca** podem passar pela IA nem por serviços de terceiros. Destinos permitidos: (1) o site nfse.gov.br, digitado pelo programa local; (2) o servidor SMTP configurado, **só por meio do `enviar_nf.py`**, para mandar a nota ao próprio cliente.

1. **Nunca** leia, abra, faça upload, converta ou liste o conteúdo da planilha de clientes (nem de cópias). Listar o nome do arquivo é ok.
2. **Nunca** use captura de tela, automação de navegador pela IA ou controle do computador em páginas do nfse.gov.br nem na janela do programa enquanto houver dados de cliente na tela.
3. **Nunca** leia a saída de um processo que esteja preenchendo uma nota.
4. Se o usuário digitar no chat o nome ou CPF de um cliente: não repita, não use em ferramenta, não salve em memória. Lembre que o nome deve ser digitado na janela local.
5. Arquivos que a IA PODE ler para manutenção: `nf_emissor.py`, `enviar_nf.py`, `config.json`, `*.bat`, `*.ps1`, `README.md`, `erros.log` (já sanitizado) e `diagnostico/` (gerado sem dados de cliente).
6. **Nunca** liste nem abra a pasta `Notas_Salvas` (os nomes dos arquivos têm o nome do cliente) nem os PDFs. Não abra `enviados.json`.
7. **Nunca** peça, leia, digite ou guarde a senha do e-mail nem a do certificado.

## Quando o usuário pedir para emitir uma nota

1. Responda em uma ou duas linhas: "Abra o atalho **Emitir NF** (ou `Emitir_NF.bat`), digite o nome do cliente na janela, confira o resumo, faça login com o certificado e, na janela 'EMITIR A NOTA AGORA?', confira e clique em Sim."
2. Se houver shell no computador do usuário, a IA pode iniciar o programa **sem passar nenhum dado** (`Emitir_NF.bat`, sem argumentos) e não lê nada da tela depois.
3. A IA nunca clica em Emitir nem aciona a emissão: quem emite é o programa local, e só depois do Sim do usuário.

## Emissão e PDF

1. Conferência: se houver qualquer pendência, o programa NÃO oferece emitir (o usuário completa e emite à mão).
2. Confirmação local (`confirmar_emissao`): resumo + "EMITIR A NOTA AGORA?" (botão padrão = Não).
3. Sim → `emitir_e_baixar`: confere que está em `/DPS/`, clica no último botão visível que começa com "Emitir" (único clique fora da trava `PROIBIDO_CLICAR`) e espera até 90 s por mensagem de sucesso ou erro.
4. PDF: o programa clica em **Baixar DANFSe** (nunca XML). **O portal pede captcha antes do download, e ele é SEMPRE resolvido pelo usuário** (nunca automatizar nem contornar). Se o PDF não chega em ~6 s, mostra uma faixa no topo do navegador e espera até 5 min, capturando o PDF por: evento de download → PDF aberto em aba → PDF novo na pasta Downloads. Confere que o arquivo começa com `%PDF-`. Na espera, use `wait_for_timeout` (nunca `time.sleep`, que trava os eventos do Playwright).
5. Número da NFS-e: lido da página ("Número da NFS-e", "NFS-e nº"; nunca o número da DPS) ou de dentro do PDF com `pypdf`. Zeros à esquerda removidos.
6. Nome do arquivo: primeiro + último nome do cliente, sem acentos, + `_NUMERO.pdf`. **Nunca sobrescreve** (`_2`, `_3`...). Sem número: `Nome_Sobrenome_SEM_NUMERO_<data_hora>.pdf`.
7. Se o clique em Emitir der erro ou ficar sem confirmação, o aviso pede para conferir no portal se a nota foi emitida ANTES de tentar de novo (evita nota duplicada).
8. `erros.log` registra só etapas técnicas, nunca dados do cliente. A tela de resultado tem dados do cliente: não salvar estrutura dela em `diagnostico`.
9. Depois de salvar o PDF, o programa pode chamar `enviar_nf.py` (desliga com `"email": {"enviar_apos_emitir": false}`).

## Envio da nota por e-mail (`enviar_nf.py`)

- Pega o PDF mais recente de `Notas_Salvas`, cruza primeiro + último nome com a planilha **localmente**, pega o e-mail e envia pelo SMTP configurado (`email.remetente`, `email.assinatura` no config).
- Conferência anti-troca: (1) nome do arquivo = primeiro + último nome da planilha; (2) o CPF do cliente precisa aparecer DENTRO do PDF (tomador), lido com pypdf; (3) todas as palavras do nome completo aparecem no PDF; (4) havendo homônimos ou grafias ~85% parecidas, mostra a lista com CPF mascarado.
- O número da NFS-e do nome do arquivo precisa bater com o de dentro do PDF; se não bater, nada é enviado.
- Antes de enviar, janela local "ENVIAR AGORA?" (padrão = Não) com destinatário, assunto e texto. Essa confirmação é **sempre** exibida e não pode ser desligada.
- No Claude Code, o envio é feito pelo agente `enviar-nf` (`.claude/agents/enviar-nf.md`), só quando esta skill o chamar.
- Não envia se: nenhum cliente confere, CPF não aparece no PDF, nome não confere, PDF sem texto legível, cliente sem e-mail, mesmo CPF com e-mails diferentes, ou arquivo não é PDF. `--verificar` só confere; `--testar` testa o login SMTP. `enviados.json` guarda só hashes dos PDFs.
- Saída para a IA: só `ENVIO_OK`, `ENVIO_VERIFICADO`, `ENVIO_CANCELADO` ou `ENVIO_ERRO: <motivo sem dados de cliente>`.
- Senha: senha de app do provedor de e-mail, gravada pelo usuário numa janela local no Gerenciador de Credenciais do Windows. A IA nunca vê, pede nem guarda.

## Instalação

- Python no Windows ("Add python.exe to PATH"). `Instalar.bat` instala `playwright`, `openpyxl` e `pypdf` e cria o atalho. Usa o Edge instalado (`"navegador": "msedge"`; pode ser `chrome`).
- Login com certificado: na tela `/EmissorNacional/Login` o programa clica no botão que contém "certificado" (no máximo 1 vez a cada 45 s), via JavaScript com `setTimeout` ("solto"): um `locator.click()` normal trava esperando a navegação, que só termina depois da escolha do certificado.
- A janela de escolha do certificado é do Windows/Edge: o programa não clica nela. `Configurar_Certificado.bat` (uma vez, como administrador) procura em `Cert:\CurrentUser\My` o certificado válido com chave privada e o CNPJ de `config.json` no titular e grava a política `AutoSelectCertificateForUrls` do Edge **só para** `https://[*.]nfse.gov.br` (o certificado é pedido por `certificado.nfse.gov.br:443`). Desfazer: `Configurar_Certificado.bat remover`. Conferir em `edge://policy`. Em PCs fora de domínio o Edge pode ignorar a política: aí o usuário escolhe o certificado à mão.
- Nunca guardar senha de certificado nem usar arquivo .pfx no programa. A sessão fica em `perfil_navegador/`.

## Configuração (`config.json`)

- Tomador = **cliente pessoa física**, identificado pelo CPF da planilha (nunca o CNPJ do prestador, que vem do login).
- Códigos fiscais ficam em `perfis/<atividade>.json`. Perfil de exemplo incluído: **psicologia** (Simples Nacional). **Confirme os códigos da sua atividade com seu contador antes de emitir.**
- Colunas da planilha: obrigatórias Nome e CPF; E-mail, Valor, Data de competência e Descrição opcionais (mapeamento por apelidos em `colunas`). Sem descrição/data, a janela local avisa e usa `descricao_padrao` / data de hoje.
- Valor Aproximado dos Tributos: NÃO mexer — o portal preenche sozinho.

## Passo a passo preenchido (ordem atual do portal, dez/2026)

Pessoas: **Data de competência primeiro** (a pergunta do IBS/CBS só aparece depois dela); IBS/CBS = Sim; Emitir como Prestador/Fornecedor; Regime de apuração (`regime_apuracao` no config; se o texto não bater, usa a primeira opção depois de "Selecione..."); Compra governamental = Não; Tomador no Brasil + CPF do cliente (clica na lupa) + e-mail; Destinatário é o próprio adquirente = Sim; Intermediário não informado.
Serviço: País Brasil; **Município primeiro** (`municipio_prestacao`); Código de Tributação Nacional; Código Complementar Municipal; Imunidade/exportação/não incidência = Não; Item da NBS; **IBS/CBS: CST e depois Classificação** (passaram para esta tela em dez/2026; a lista de classificação depende do CST); Indicador da operação; Descrição.
Valores: Valor da operação/serviço prestado; ISSQN com exigibilidade suspensa = Não, retenção = Não, benefício municipal = Não (o programa busca pela pergunta, porque o título da seção mudou); **Ajuste da base de cálculo do ISSQN e/ou IBS/CBS = Não** (seção nova); Outros Tributos em branco; CST/Classificação aqui só se o portal ainda mostrar (opcional). Valor Aproximado dos Tributos: não mexer.

## Como o portal funciona

- Listas: **Select2** (Município, Código de Tributação Nacional) e **Chosen** (Complementar, NBS, Indicador, CST, Classificação). O `<select>` original fica escondido; o programa escolhe via jQuery (`val().trigger('change')` + `chosen:updated`) e confere pelo texto visível (`.select2-selection__rendered`, `.chosen-single span`).
- Cascatas: Município → Código de Tributação → Complementar; CST → Classificação. Escolha o Município primeiro: o Código de Tributação fica desativado e vazio até lá.
- O portal muda a ordem e os títulos das seções com frequência. Quando um campo falhar, rode `Diagnostico.bat` e ajuste a ordem em `montar_telas()`; prefira buscar pela pergunta (`"secao": None`) a depender do título da seção.
- Depois do login o portal cai em `/EmissorNacional/Dashboard`; a tela de emissão é **só** `/DPS/Pessoas` (outras páginas `/DPS/`, como `/DPS/NFSe/Index`, fazem o programa reabrir a emissão).
- Navegador — **modo `pipe` (padrão, `"modo_navegador": "pipe"`)**: o Playwright abre o Edge (`channel=msedge`, perfil `perfil_navegador/`) por canal interno, **sem porta de rede**. O Edge é processo filho do programa: depois da emissão e do envio, o programa espera (com `wait_for_timeout`) o usuário fechar o navegador. Na abertura, fecha um Edge antigo que tenha ficado com a porta de depuração, para liberar o perfil.
- **Modo reserva `"cdp"`**: Edge normal com porta de depuração, conectado via CDP. Menos seguro (qualquer programa do computador pode se conectar à porta enquanto ela está aberta); use só se o login com certificado falhar no modo pipe.
- Uma cópia do programa por vez (trava por porta + arquivo `.pid`; fechar a cópia anterior fecha também o Edge filho).
- Antivírus com inspeção de HTTPS (ex.: Kaspersky) pode causar `ERR_CONNECTION_RESET` no login com certificado: adicione `nfse.gov.br`, `*.nfse.gov.br` e `*.acesso.gov.br` como endereços confiáveis.

## Manutenção

1. Rode `Diagnostico.bat`: percorre as telas com "Tomador não informado" e valor fictício R$ 1,00, **sem dados de cliente**, e salva `diagnostico/tela_*.json`. NÃO emita essa nota.
2. Compare os rótulos reais com `montar_telas()` e ajuste textos ou a lógica de select.
3. Mantenha `PROIBIDO_CLICAR` e a checagem em `_clicar()`. O único clique em Emitir é o de `emitir_e_baixar()`, depois de `confirmar_emissao()` = Sim e sem pendências. Nunca remova a confirmação local. Não adicione telemetria, rede ou logs com dados de cliente.

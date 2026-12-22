# Envio automático de notas fiscais e boletos

Programa para Windows que envia por e-mail as notas fiscais e os boletos de cada cliente, organizados em pastas, e arquiva os arquivos depois do envio.

Feito para a rotina de uma loja que emitia as cobranças manualmente e mandava um e-mail por vez. Uma tarefa de 20 a 25 minutos por dia passou a ser feita em alguns cliques.

![Lista de envios](imagens/lista.png)

## Como funciona

1. Você escolhe a pasta principal. Cada subpasta é uma administradora ou cliente.
2. O programa pega os PDFs soltos em cada subpasta, sem entrar nas pastas de dentro.
3. Confere se cada nota (`NF 1001 - CLIENTE.pdf`) tem o seu boleto (`1001 - CLIENTE.pdf`).
4. Monta um e-mail por subpasta, com "Bom dia" ou "Boa tarde" conforme o horário, e envia pelo Zoho Mail.
5. Depois que o servidor aceita, move os arquivos para a pasta `Enviados`.

Na pasta `Outros`, o destinatário é encontrado pelo nome do cliente no nome do arquivo. Clientes sem cadastro não são tocados.

![Organização das pastas](imagens/pastas.png)

## Cuidados contra erro

Como são cobranças de clientes reais, a maior parte do código existe para evitar enganos:

- **Três modos:** Simulação (não envia nem move), Teste (envia só para você) e Envio real, com confirmação.
- **Conferência:** avisa quando falta a nota ou o boleto, ou quando o nome não bate.
- **Ordem segura:** envia tudo primeiro e só depois move o que foi aceito. Se mover falhar, desfaz, para não separar nota e boleto.
- **Sem cobrança em dobro:** um histórico registra o que já saiu. Se a conexão cair no meio, o envio fica como "incerto" e não é repetido sozinho.
- **Senha protegida:** guardada com a DPAPI do Windows, só abre no mesmo usuário e computador, e só depois de o servidor aceitar.

![Confirmação antes do envio](imagens/confirmacao.png)

## Tecnologias

- Python 3, só com a biblioteca padrão
- Tkinter na interface
- `smtplib` com SSL para o envio
- `ctypes` para usar a DPAPI do Windows

## Como usar

1. Instale o Python 3 pelo [python.org](https://www.python.org/downloads/).
2. Baixe esta pasta e abra `Abrir envio de notas.bat`.
3. Em **Minha conta**, informe o e-mail do Zoho. A senha é pedida no primeiro envio.
4. Cadastre os destinatários no botão **E-mails** ou copie `emails.exemplo.csv` para `emails.csv`.
5. Comece pela **Simulação**.

O assunto do e-mail pode ser trocado na chave `assunto` do `config.ini`, criado na primeira abertura. O texto fica em `texto_do_email.txt`.

Os arquivos com dados reais (`emails.csv`, `config.ini`, histórico) ficam no `.gitignore` e não vão para o repositório.

## Sobre o desenvolvimento

O código foi escrito com apoio de IA (Claude). Fiquei com o mapeamento do processo, as regras, os testes no uso real e os ajustes até funcionar na rotina da loja.

![Resultado do envio](imagens/resultado.png)

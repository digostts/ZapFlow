# ZapFlow Pro

Automação desktop em Python para organizar o envio de mensagens personalizadas pelo **WhatsApp Web** a partir de planilhas Excel.

O ZapFlow lê arquivos de uma pasta, identifica os contatos em cada planilha e prepara o envio de mensagens com o nome de cada pessoa. Também permite anexar uma imagem e registra o status dos envios diretamente no arquivo, ajudando a evitar o reenvio de linhas já processadas.

> **Status do projeto:** versão inicial / experimental. O fluxo depende da interface do WhatsApp Web e de automação de teclado e mouse. Ainda não é uma integração oficial com a API do WhatsApp.

## Funcionalidades

- **Leitura em lote:** percorre arquivos `.xlsx` e `.xls` de uma pasta selecionada.
- **Múltiplas abas:** verifica as planilhas de cada arquivo.
- **Mensagens personalizadas:** substitui o marcador `{nome}` pelo nome encontrado na coluna `nome`.
- **Imagem opcional:** permite selecionar uma imagem para anexar à mensagem.
- **Controle de envio:** cria ou atualiza a coluna `status` e marca como `Enviado` as linhas processadas.
- **Retomada:** ignora linhas cujo status já esteja marcado como `Enviado`.
- **Execução periódica:** permite configurar o intervalo, em minutos, entre ciclos de verificação.
- **Registro de atividade:** exibe mensagens, etapas e erros em uma área de log.
- **Persistência da pasta:** salva a última pasta selecionada no arquivo local `zapflow_config.txt`.

## Tecnologias utilizadas

- Python
- CustomTkinter
- Pandas
- PyAutoGUI
- Pillow
- OpenPyXL
- PyWin32 (clipboard de imagem no Windows)

## Requisitos

- Python 3.10 ou superior (recomendado).
- Windows para o fluxo de anexar imagens pelo clipboard.
- WhatsApp Web acessível no navegador, com a sessão já autenticada.
- Arquivos Excel com as colunas necessárias.

## Instalação

Clone o repositório:

```bash
git clone https://github.com/digostts/ZapFlow.git
cd ZapFlow
```

Crie e ative um ambiente virtual:

```bash
python -m venv .venv
```

No Windows:

```powershell
.venv\\Scripts\\activate
```

Instale as dependências:

```bash
pip install customtkinter pandas pyautogui pillow openpyxl pywin32
```

## Como usar

1. Execute o programa:

   ```bash
   python ZapFlow.py
   ```

2. Clique em **Escolher Pasta com Planilhas** e selecione a pasta que contém os arquivos Excel.
3. Opcionalmente, selecione uma imagem para anexar às mensagens.
4. Escreva a mensagem. Use `{nome}` no ponto em que o nome do contato deve aparecer.
5. Defina o intervalo entre os ciclos de verificação, em minutos.
6. Faça um teste com poucos contatos e confira o resultado antes de processar uma lista maior.
7. Clique em **LIGAR MOTOR** para iniciar. Use **DESLIGAR** para encerrar o programa.

### Formato das planilhas

Cada aba que deve ser processada precisa conter, no mínimo, estas colunas:

| Coluna | Obrigatória | Descrição |
|---|---|---|
| `nome` | Sim | Nome usado na personalização da mensagem. |
| `contato` | Sim | Número de telefone do destinatário, com DDD. |
| `status` | Não | Controle de processamento. É criada automaticamente quando não existe. |

Exemplo:

| nome | contato | status |
|---|---|---|
| Ana | 71999990000 | |
| Carlos | 71988887777 | Enviado |

Os nomes das colunas são normalizados para letras minúsculas e espaços nas extremidades são removidos. O número é tratado para remover caracteres não numéricos e um prefixo inicial `55`, quando presente.

### Exemplo de mensagem

Entrada:

```text
Olá {nome}, tudo bem? Temos uma atualização para você.
```

Mensagem preparada para a linha de Ana:

```text
Olá Ana, tudo bem? Temos uma atualização para você.
```

## Observações importantes

- O envio é realizado por automação do navegador, usando o WhatsApp Web, e não por uma API oficial.
- O programa depende de tempos fixos de espera e do foco/estado da janela do navegador. Mudanças na interface, lentidão da conexão ou interrupções podem afetar a execução.
- O status `Enviado` é gravado após a rotina de envio ser executada. Isso não representa uma confirmação de entrega ou leitura pelo destinatário.
- Faça cópias de segurança das planilhas antes de executar o programa. Os arquivos originais são atualizados.
- Teste primeiro com uma planilha pequena e números autorizados. Respeite o consentimento dos destinatários, as regras aplicáveis de proteção de dados e os termos do WhatsApp. Evite mensagens não solicitadas ou envios em massa.
- O recurso de anexar imagem utiliza o clipboard nativo do Windows e requer PyWin32. Em outros sistemas operacionais, esse fluxo não está implementado.
- O intervalo configurado é aplicado entre ciclos de processamento. O envio também possui pausas internas para aguardar o WhatsApp Web.

## Estrutura atual

```text
ZapFlow/
└── ZapFlow.py
```

Arquivos de configuração e dependências locais são gerados/instalados no ambiente de execução e não fazem parte da estrutura mínima do repositório.

## Melhorias futuras

- Separar interface, leitura de planilhas e automação em módulos.
- Adicionar validação prévia dos contatos e pré-visualização das mensagens.
- Permitir configurar tempos de espera e comportamento do navegador.
- Implementar logs persistentes e relatórios de execução.
- Avaliar uma integração oficial, quando aplicável, para reduzir a dependência de automação da interface.

## Autor

**Rodrigo Santos**

Repositório: https://github.com/digostts/ZapFlow

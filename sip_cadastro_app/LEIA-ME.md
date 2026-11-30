# SIP · Cadastro e Permissões

Aplicativo de janela única que substitui os três scripts:
**cadastro → busca do ID do usuário → atribuição de permissão**.

## Gerar o .exe (uma vez)
1. Tenha o Python 3.10+ instalado no Windows.
2. Dê dois cliques em **`gerar_exe.bat`**.
3. O programa sai em **`dist\SIP-Cadastro.exe`**. É só copiar esse arquivo para quem vai usar (não precisa Python na outra máquina).
   Se o antivírus reclamar do arquivo único, troque `--onefile` por `--onedir` no `.bat` e distribua a pasta `dist\SIP-Cadastro`.

Para testar sem gerar o .exe: `py -m pip install -r requirements.txt` e depois `py app_sip.py`.

## Como usar
1. **Ambiente**: Homologação (URL já preenchida) ou Produção (informe a URL do serviço uma vez; ela fica salva).
2. **Chave de acesso**: digite a cada uso. Ela **não é gravada** em arquivo nenhum.
3. **Valores padrão**: ID do sistema, ID do perfil e StaOperacao da permissão. Valem para todas as linhas em que a planilha não trouxer a coluna (ou a célula estiver vazia).
4. **Planilha**: *Escolher planilha…* (ou *Baixar modelo*). O aplicativo mostra uma prévia e já aponta erros e avisos.
5. **Iniciar**. Em Produção o aplicativo pede uma confirmação antes.
6. Ao final é gerado `relatorio_sip_AAAAMMDD_HHMMSS.xlsx` na mesma pasta da planilha.

## Colunas da planilha
| Coluna | Obrigatória | Observação |
|---|---|---|
| `cpf` | sim | vai como `IdOrigem`; zeros à esquerda são recompostos |
| `sigla` | sim | login (se for fórmula no Excel, a planilha precisa ter sido salva pelo Excel para o valor existir) |
| `nome` | sim | |
| `id_orgao` | sim | usado no cadastro e em `IdOrgaoUsuario`/`IdOrgaoUnidade` da permissão |
| `id_unidade` | sim | |
| `id_perfil` | não | só se diferir do perfil padrão |
| `sistema` | não | só se diferir do sistema padrão |
| `staoperacao` | não | só se diferir do padrão |

## O que cada etapa faz
1. **Cadastro** (`replicarUsuario`, `StaOperacao=C`). "Já existe" conta como sucesso e segue adiante.
2. **Busca do ID** (`carregarUsuariosSemPermissao`): uma consulta por sistema, sem filtros; casa cada usuário pela **sigla** (mesma normalização do script anterior: maiúscula, sem `.` `-` espaços) e pega o ID da chave `0` (a sigla vem na chave `3`).
3. **Permissão** (`replicarPermissao`) usando o ID encontrado. Data inicial = hoje, `SinSubunidades = N`.

Se uma linha falha numa etapa, ela **não segue** para a próxima e o relatório diz onde parou.

## Status no relatório (`status_final`)
- `CONCLUIDO`: cadastrado e com permissão atribuída.
- `DADOS_INCOMPLETOS`: faltou algum campo obrigatório (não foi enviada).
- `FALHA_CADASTRO`: o SIP recusou o cadastro (veja `detalhe`).
- `FALHA_BUSCA_ID`: não foi possível obter o ID. Dois casos:
  - `NAO_ENCONTRADO`: o usuário não está na lista de "sem permissão" (pode já ter permissão no sistema, ou o cadastro não foi efetivado).
  - `AMBIGUO`: há mais de um usuário sem permissão com a mesma sigla (por exemplo, em órgãos diferentes). **Não é atribuída permissão automaticamente**, para não dar acesso à pessoa errada; resolva manualmente. A coluna `retorno_sip` traz os dados que o SIP devolveu.
- `FALHA_PERMISSAO`: o SIP recusou a permissão (ex.: "Nenhum perfil encontrado [IdSistema=…, IdPerfil=…]").
- `VERIFICAR_PERMISSAO`: resposta sem `true` nem erro; confira no SIP.
- `INTERROMPIDO` / `NAO_PROCESSADO`: o processo foi cancelado ou o servidor ficou inacessível (3 falhas seguidas).

## Reprocessar
Carregue o **relatório** como se fosse a planilha: as linhas `CONCLUIDO` são puladas (opção marcada por padrão) e as demais rodam de novo. As colunas do relatório são compatíveis com a entrada.

## Arquivos
- `app_sip.py`: interface. `sip_core.py`: regras e chamadas SOAP.
- Configurações (ambiente, URL de produção, sistema/perfil padrão) ficam em `%USERPROFILE%\.sip_cadastro_config.json` (sem a chave).

# SageBonis — Contexto do Projeto

## Relações e reporte (desde 09/11/2026)

Regras fixas (domínio, dados sensíveis, Git) em `~/.claude/CLAUDE.md`. Mapa dos projetos,
relações e protocolo de reporte no [Notion](https://app.notion.com/p/4130473d5eea819d82cfc8952da1ea45). A antiga pasta ContextoPessoal foi
aposentada: referências a ela abaixo são históricas.

- **Relações:** só a trilha Simples (import/export); a trilha Completa pertence ao outro domínio e não se carrega. Correções podem ser portadas à mão, uma a uma.
- **Reporte:** estado no README (Roadmap) e `docs/`; pendências na página SageBonis do Notion; auditorias fora do repositório. Repositório **público**: nada de dado de cliente.

**Sessão de 21/12/2026:** correções do parecer técnico de 21/12 (PR #2, incorporado no mesmo dia): exportação (quebra de linha em valor, Origem fora da pasta, `.bak`
com rotação para `backup_AAAAMMDD-HHMMSS/`, código desconhecido na Gera), falha de leitura como
ERRO no status, `.gitignore`, preâmbulo comum, código morto, lint (`ruff.toml`) e permissões na CI,
`__version__` + `CHANGELOG.md` conferidos por `tests/smoke_test_consistencia.py`. Ficaram para
depois a refatoração de `parse_dat_file` em máquina de estados (M2), o objeto de resultado da
importação no lugar de `ACUMULADO_IMPORTACAO` (M4) e a migração dos testes para pytest (B2).
No mesmo dia, com o ok do Victor, o **histórico público foi reescrito** (`git filter-repo`) e
publicado por ele: saíram `completa/`, `PLANEJAMENTO.md`, o lock do LibreOffice, os nomes de
empresa, cliente e instalação nos textos e nas mensagens de commit, e o telefone de contato de
todas as versões do README, da macro e da planilha (a célula de contato da aba Geral aponta para
as Issues). Os `.ods` das releases v1.0.0 e v1.0.1 foram trocados. Os hashes mudaram (os citados
aqui já são os novos); os PRs #1 a #4 ainda guardam referências aos commits antigos até o suporte
do GitHub removê-las.

**Sessão de 15/12/2026:** release
[v1.0.1](https://github.com/vbonesi/SageBonis/releases/tag/v1.0.1) publicada (`2a48569`, CI verde).
Portada da variante privada a pintura das linhas alternadas em lote (`96302f9`,
`_pintar_linhas_alternadas`): importação do teste de volume de 7,2 s para 1,9 s, com teste da listra
célula a célula em `teste_uno_roundtrip_perdas.py`. Os dois motores foram comparados função a
função: nada mais a portar até esta data (o resto difere em comentários ou é da Completa). O Victor
confirmou que o motor simples é dele e pode ser portado para cá; a Completa continua fora. Em
release nova, atualizar `__version__` e o cabeçalho da macro, o README e o `CHANGELOG.md`
**antes** do `inject` (o `smoke_test_consistencia.py` reprova se um ficar para trás).

**Sessão de 01/12/2026:** plano executado e publicado (`13830d9`, CI verde em Node 24).
Teste de volume (`tests/teste_uno_volume.py`, 5 suítes), contato via Issues (telefone fora do
README e da macro; desde 21/12 também fora do histórico e da planilha) e release
[v1.0.0](https://github.com/vbonesi/SageBonis/releases/tag/v1.0.0) com o `.ods`. Roadmap do
README sem item aberto. Restam só pendências do Victor (V7 no Notion): lixeira/versões do
Drive, avaliar notificação e guardar a senha dos `.gpg`.

**Auditoria de 28/10/2026:** [linha de base e retomada](docs/AUDITORIA-2026-10-28.md). Quatro suítes aprovadas em `a023f92`; alterações posteriores exigem validação própria.

## O que é
Ferramenta para editar em massa a base de dados do **SAGE** (Sistema Aberto de
Gerenciamento de Energia) usando o **LibreOffice Calc**. A planilha `SageBonis.ods`
importa vários arquivos `.dat`, organiza as entidades em abas, permite edição em massa
e exporta de volta para arquivos `.dat`.

Autor: Victor Bonesi · Repo: https://github.com/vbonesi/SageBonis · Licença: GPLv3.

## Escopo (importante)
O projeto faz **uma coisa**: import/export de base `.dat` com edição em massa no meio.
Recursos avançados — verificador de base, unificação de pontos, assistente de
protocolo/IED — foram desenvolvidos como variante "Completa" e, **desde 19/09/2026**,
seguem como ferramenta interna e privada, fora deste repositório. Aqui não
se empilha funcionalidade avançada: o valor desta planilha é ser rápida e previsível.

Os dois núcleos **divergem de propósito** — não há sincronização automática entre os
repositórios. Melhoria de import/export feita lá pode ser trazida pra cá à mão, e
vice-versa.

## Arquitetura
- **`ImportadorSAGE.py`** — a macro do LibreOffice. É o cérebro: parser de `.dat`,
  importação/exportação, formatação (zebra, cores), diagnóstico. Toda a lógica vive aqui.
- **`SageBonis.ods`** — a planilha (ZIP no formato ODF). Contém as abas de trabalho, uma
  cópia embutida da macro em `Scripts/python/ImportadorSAGE.py` (location=document) e o
  menu/barra `SageBonis`.
- **`sync_macro.py`** — sincroniza `ImportadorSAGE.py` ↔ macro embutida no `.ods` sem
  abrir o LibreOffice.
- **`tests/`** — smoke tests (parser, round-trip, exportação, consistência; rápidos, sem
  LibreOffice) e round-trip import/export via UNO real. `python tests/run_all.py`.
- **`.github/workflows/testes.yml`** — roda lint (`ruff check`, regras em `ruff.toml`) e a
  suíte a cada push/PR e reprova macro fora de sincronia com o `.ods`.
- **`CHANGELOG.md`** — histórico de versões (antes no README).

## Conceitos do domínio
- Abas de dados: `PDS`, `PDF`, `PDD`, etc. (uma por entidade SAGE).
- Abas de configuração (ignoradas na exportação): `Geral`, `MaisUsadas`,
  `EntidadeAtributoValor`, `opmsk`, `Cores`. **São protegidas com senha** — o LibreOffice
  ignora em silêncio escrita de cor/conteúdo nelas via macro.
- **Coluna "Gera"** controla a exportação por linha: `x` ativo, `c` comentado, `n`
  comentário simples, `i` include, `u` include comentado, `q` ignora.
- Encoding dos `.dat`: exporta em `latin-1` (ISO-8859-1, padrão do SAGE), importa
  tentando `utf-8` antes de `latin-1`.
- Lista de entidades da importação/exportação parcial: coluna C da aba `Geral`, da linha
  14 até o fim da área usada.

## Fluxo de atualização da macro
O `.ods` tem sua própria cópia da macro, que pode divergir do `ImportadorSAGE.py`:

```bash
python sync_macro.py status    # mostra o diff (sai com código 1 se divergirem)
python sync_macro.py extract   # macro do .ods  -> ImportadorSAGE.py  (puxar)
python sync_macro.py inject    # ImportadorSAGE.py -> macro do .ods    (empurrar)
```

`inject` cria um `.ods.bak` e preserva a regra do ODF (mimetype como primeira entrada e
sem compressão). Decida qual lado é a fonte da verdade antes de gravar.

## Convenções de manutenção
- Fonte da verdade da lógica = `ImportadorSAGE.py` da raiz.
- Após editar a macro, rodar `python sync_macro.py inject` e commitar `.py` + `.ods`
  juntos — a CI reprova se ficarem diferentes.
- `auditoria/` fica fora do Git (relatórios e execução ficam só na cópia em nuvem).
- `AGENTS.md` é cópia exata deste arquivo: editar aqui e copiar para lá (o teste de
  consistência confere).

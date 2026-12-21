# SageBonis - Editor Rápido para Base de Dados SAGE

**Auditoria de 28/10/2026:** [resultados, limites e próximos passos](docs/AUDITORIA-2026-10-28.md). Os testes se referem à revisão indicada no registro; alterações posteriores precisam de validação própria.

**Versão atual:** 1.0.1

O SageBonis é uma ferramenta em LibreOffice Calc projetada para otimizar a edição da base de dados do **SAGE (Sistema Aberto de Gerenciamento de Energia)**. Ela importa múltiplos arquivos `.dat`, organiza as entidades em abas, permite a edição em massa e exporta a configuração de volta para múltiplos arquivos `.dat` de forma controlada.

A macro lê da aba "MaisUsadas" a ordem das abas, as cores e a prioridade de colunas. As abas de configuração
(`Geral`, `MaisUsadas`, `EntidadeAtributoValor`, `opmsk` e `Cores`) ficam de fora da importação e da exportação.

O histórico de versões está no [CHANGELOG](CHANGELOG.md).

## Guia Rápido

### Passo 1: Instalar a Macro

Para que os botões da planilha funcionem, a macro `ImportadorSAGE.py` precisa estar disponível. Há três caminhos:

#### Método 0: Macro embutida no `.ods` (Mais simples)

A partir da versão 0.9.2, o arquivo `SageBonis.ods` **já traz a macro embutida** (em `Scripts/python/ImportadorSAGE.py`, executada com `location=document`). Basta abrir a planilha e, quando o LibreOffice perguntar, **habilitar as macros do documento**. Não é preciso copiar nada para a pasta do usuário.

> Para confiar nas macros do documento sem o aviso a cada abertura, ajuste em `Ferramentas > Opções > LibreOffice > Segurança > Segurança de macros`.

#### Método 1: Copiando o Arquivo

Copie o arquivo `ImportadorSAGE.py` para a pasta de scripts do seu usuário no LibreOffice.

- **Windows:**

    1.  Abra o Executar (`Win + R`) e cole o caminho:

        ```
        %APPDATA%\LibreOffice\4\user\Scripts\python
        ```

    2.  Pressione Enter e cole o arquivo `.py` nesta pasta.

- **Linux:**

    1.  Abra o terminal e execute o comando para copiar o arquivo (ajuste o caminho de origem se necessário):

        ```bash
        cp ImportadorSAGE.py ~/.config/libreoffice/4/user/Scripts/python/
        ```

*(Nota: O número `4` no caminho pode variar dependendo da sua versão do LibreOffice.)*

#### Método 2: Pela Interface do LibreOffice

1.  Abra o LibreOffice Calc.
2.  Vá em `Ferramentas > Macros > Organizar macros > Python...`.
3.  Clique em `Minhas macros` e depois em `Novo`. Dê o nome `ImportadorSAGE` e clique em OK.
4.  O editor de scripts abrirá. Apague todo o conteúdo e cole o código do arquivo `ImportadorSAGE.py` no lugar.
5.  Salve (`Ctrl + S`) e feche o editor.

### Passo 2: Uso da Planilha

1.  **Importar:**
    - Coloque todos os seus arquivos `.dat` em uma pasta.
    - Abra `SageBonis.ods`. Na aba **Geral**, cole o caminho completo da pasta no campo correspondente.
    - Clique no botão **`Importar Arquivos .dat`**. A planilha irá processar os arquivos e criar/preencher as abas, aplicando cores e ordenação de acordo com as configurações da aba `MaisUsadas`.
    - Para importação parcial, preencha o campo na aba `Geral` com as entidades desejadas ou selecione a aba da entidade e use o botão **`Importar Parcial`**.

2.  **Editar:**
    - Navegue pelas abas (`PDS`, `PDF`, `PDD`, etc.) para editar os dados.
    - A formatação em "estilo zebra" ajuda a visualizar as linhas de forma mais clara.
    - Utilize a **coluna "Gera"** para definir como cada linha será tratada na exportação (veja detalhes abaixo).

3.  **Exportar:**
    - Após a edição, clique no botão **`Exportar para .dat`** para exportar todas as entidades.
    - Para exportar apenas a aba ativa ou a lista de entidades na aba `Geral`, use o botão **`Exportar Parcial`**.
    - Os arquivos finais (ex: `pds.dat`) serão salvos na pasta de destino na aba `Geral`.

## Funcionalidades Dinâmicas

- **Ordenação Personalizada:** A macro lê a aba `MaisUsadas` para determinar a ordem de importação das abas e também a ordem de exibição das colunas de atributos, o que torna a visualização mais organizada.
- **Cores de Abas:** As cores de cada aba podem ser definidas na aba `MaisUsadas`, permitindo uma identificação visual rápida.
- **Efeito Zebra:** As linhas importadas são formatadas com cores alternadas para melhorar a legibilidade.

## A Coluna "Gera"

Esta coluna é o principal controle da exportação. Ela indica à macro o que fazer com cada linha de dados.

- `x`: **Exportar Ativo** - A linha será convertida em um bloco de configuração padrão e ativo no arquivo `.dat` final.
- `c`: **Exportar Comentado** - A linha será convertida em um bloco de configuração, mas todas as suas linhas serão comentadas com um ponto e vírgula (`;`). Útil para desativar pontos sem perdê-los.
- `n`: **Exportar como Simples Comentário** - A linha será exportada como uma única linha de comentário. O texto do comentário deve estar na coluna ao lado da coluna "Gera".
- `i`: **Include Ativo** - A linha será convertida em um include, com o caminho inserido na coluna C.
- `u`: **Include Comentado** - A linha será convertida em um include comentado, com o caminho inserido na coluna C. Útil para desativar includes sem perdê-los.
- `q`: **Ignora Linha** - A linha será ignorada na exportação.

Se a célula na coluna "Gera" estiver vazia, a linha será ignorada durante a exportação.

## O que o round-trip garante

Importar uma base e exportá-la de volta **não perde nada que o carregador do SAGE leia** — foi
conferido carregando a base original e a exportada no carregador do SAGE (`AtualizaBD fria fonte`) e
comparando a listagem de todos os registros lidos. Para isso a macro faz, de propósito:

- **`.dat` vazio é mantido**: um arquivo sem registro nenhum que algum `#include` aponta vira uma linha
  `Gera = n` com texto vazio e sai como `;`. Sem ele o `#include` ficava pendurado e o SAGE **aborta a carga**.
- **`#include` de arquivo que não termina em `.dat`** (`ocr.dat.novo`, `pdd.dat.rgv`) é seguido e importado.
  Backups e variantes que nenhum `#include` ativo aponta continuam de fora.
- **Um `.dat` que mais de uma aba alimenta** (o `#include` que o abre mora na aba do nome do arquivo, os
  blocos na da entidade) sai inteiro, uma vez só — também na exportação parcial.
- **Um registro com `;ENTIDADE` no meio** continua sendo um registro só (o carregador ignora toda linha que
  começa com `;`).
- **Linha fora do formato** (um rodapé sem `;`) é mantida como comentário; **atributo repetido** no bloco: vale
  o último e o anterior fica como comentário.
- **A importação total esvazia as abas de entidade** que sobraram de uma base anterior (elas iam para a pasta
  de saída junto com a base nova); o status diz quais. Um `.dat` com nome de aba de configuração
  (`geral.dat`, `cores.dat`...) não é importado.
- **Acentos**: `.dat` em UTF-8 é lido como UTF-8 e sai em Latin-1 (o que o SAGE espera). O espaço não-quebrável
  é preservado. A ordem das colunas é estável: exportar duas vezes dá os mesmos bytes.

Normalizações sem consequência para o SAGE: atributo de valor vazio (`OBSRV =`) é omitido (para o carregador
vazio e ausente são a mesma coisa), a ordem dos atributos no bloco, os comentários (vão para o topo do
bloco), as linhas em branco, `# include`/`#include` e o fim de linha (a exportação usa o do sistema onde a
planilha roda, LF no Linux e CRLF no Windows, e não o do arquivo original). Cada arquivo é lido em UTF-8 e, se não for UTF-8 válido, em Latin-1; o status
da importação conta quantos tinham acento em UTF-8, porque eles voltam em Latin-1.

O status também avisa o que a exportação teve de ajustar: quebra de linha dentro de um valor (vira espaço;
uma quebra no meio de um bloco comentado fazia a continuação sair sem `;`), código desconhecido na coluna
"Gera" e linha sem Origem (as duas ficam de fora). Um arquivo que a importação não consegue ler (permissão,
disco) aparece como **ERRO** no status, porque ele fica fora da planilha e a exportação não o recria.

## Aba `opmsk`

A planilha também contém uma aba auxiliar chamada `opmsk`, que pode ser usada para facilitar o cálculo e a configuração das máscaras de bits do protocolo 61850.

## Precauções e Boas Práticas

- ⚠️ **Backup é Essencial:** A função de exportação **sobrescreve** o arquivo de saída, mas guarda a versão anterior como `.bak` ao lado dela. Se já existir um `.bak` de uma exportação anterior, ele não é apagado: vai para uma subpasta `backup_AAAAMMDD-HHMMSS/` nova da pasta de destino (uma por exportação), então o original sobrevive a várias exportações seguidas. O arquivo novo é gravado primeiro num temporário `.tmp` exclusivo (que não segue link simbólico) e só então troca de lugar com o antigo, para que uma falha no meio não deixe um `.dat` pela metade.
- **Origem dentro da pasta de destino:** uma Origem que sai da pasta de destino (`../fora.dat`, caminho absoluto) não é gravada e aparece como erro no status.
- **Caminho Absoluto:** Use o caminho completo (absoluto) para a pasta dos arquivos `.dat` para evitar erros.
- **Revisão:** Antes de exportar, revise a coluna "Gera" para garantir que apenas os pontos desejados estão marcados com `x` ou `c`.

## Como Configurar Atalhos de Teclado no LibreOffice

Para agilizar seu fluxo de trabalho, você pode associar as macros a atalhos de teclado.

1.  No LibreOffice Calc, vá em `Ferramentas > Personalizar...`.
2.  Na janela que se abrir, selecione a aba `Teclado`.
3.  No campo `Categoria`, procure por `Macros do LibreOffice`.
4.  No campo `Macro`, expanda `Minhas Macros > ImportadorSAGE` (métodos 1 e 2) ou, para a macro embutida (método 0), `SageBonis.ods > ImportadorSAGE`, e selecione uma das funções (por exemplo, `importar_dats`). Com a macro embutida, a planilha precisa estar aberta para aparecer na lista, e o atalho só funciona com ela aberta.
5.  No campo `Teclas de atalho`, selecione o atalho desejado (`Ctrl + Shift + S` para `importar_dats`).
6.  Clique no botão `Modificar`.
7.  Repita o processo para as outras macros:
    - `importar_parcial` -> `Ctrl + Shift + D`
    - `exportar_dats` -> `Ctrl + Shift + W`
    - `exportar_parcial` -> `Ctrl + Shift + E`
8.  Clique em `OK` para salvar as configurações.

## Para Desenvolvedores: sincronizar a macro embutida

Como o `.ods` é um arquivo ZIP, ele guarda sua própria cópia da macro em
`Scripts/python/ImportadorSAGE.py`. Essa cópia pode divergir do
`ImportadorSAGE.py` da raiz do projeto. O utilitário `sync_macro.py` mantém os
dois em sincronia **sem precisar abrir o LibreOffice**:

```bash
python sync_macro.py status    # mostra o diff entre o .py e a macro embutida
python sync_macro.py extract   # macro do .ods  -> ImportadorSAGE.py  (puxar p/ disco)
python sync_macro.py inject    # ImportadorSAGE.py -> macro do .ods    (empurrar p/ planilha)
```

Fluxo recomendado: edite `ImportadorSAGE.py`, rode `python sync_macro.py inject`
(ele cria um `.ods.bak` automático e preserva a estrutura do ODF) e versione os
dois arquivos juntos no mesmo commit. O `ImportadorSAGE.py` da raiz é a fonte da
verdade.

## Roadmap

O SageBonis é focado em fazer bem uma coisa: **importar a base `.dat` para a planilha,
editar em massa e exportar de volta**, sem atrito e sem surpresa no formato. As
melhorias daqui vêm nessa direção — parser, encoding, desempenho, diagnóstico claro
quando algo dá errado.

**Próximos passos (revisão de 09/11/2026):**

- [x] **Desempenho com base grande:** `tests/teste_uno_volume.py` importa e exporta uma base
  sintética de 50 mil blocos (PDS, PDF e CNF, com Latin-1, includes e blocos comentados).
  Medido em 01/12/2026 (LibreOffice do sistema, máquina local): importação ≈ 8 s, exportação
  ≈ 0,3 s. O teste reprova acima de 30 s / 3 s (≈ 3× o medido), para pegar regressão, não
  para cravar tempo absoluto. Em 15/12/2026 a pintura das linhas alternadas passou a ser feita
  em lote e a importação do mesmo teste caiu de 7,2 s para 1,9 s.
- [x] **Versão estável para baixar** ([v1.0.0](https://github.com/vbonesi/SageBonis/releases/tag/v1.0.0)): publicar uma *release* com o `.ods` (macro embutida)
  anexado, para quem só quer usar a ferramenta sem clonar o repositório.
- [x] **CI em dia:** atualizar `actions/checkout` para a versão que roda em Node 24. O runner
  já avisa que o Node 20 está obsoleto.

> **Sobre os recursos avançados:** verificador de base, unificação de pontos e
> assistente de protocolo/IED foram desenvolvidos como uma variante deste projeto e,
> desde 09/2026, seguem como ferramenta interna e privada, fora deste repositório, onde
> nasceram e são usados. O SageBonis continua aberto sob GPLv3 com a parte de
> import/export, e recebe de volta as melhorias que aparecerem nessa parte.

## Testes

```bash
python tests/run_all.py            # tudo
python tests/run_all.py --sem-uno  # só o smoke test (sem LibreOffice)
```

O teste UNO deve usar o Python e o LibreOffice da mesma instalação. Se houver
outro `soffice` antes do sistema no `PATH`, selecione o executável explicitamente:

```bash
SAGEBONIS_SOFFICE=/usr/bin/soffice /usr/bin/python3 tests/run_all.py
```

- `tests/smoke_test_parser.py` — o parser de `.dat` contra fixtures: bloco ativo e
  comentado, entidade com dígito no nome, `utf-8` e `latin-1`, CRLF, includes e
  comentários soltos. Roda em segundos, sem LibreOffice.
- `tests/teste_uno_roundtrip.py` — sobe um `soffice --headless`, importa uma base
  sintética numa cópia descartável do `.ods` e exporta de volta, conferindo o que a
  ferramenta promete: acento em Latin-1, includes, blocos comentados, linhas ignoradas,
  backup `.bak` e exportação parcial. **Nunca escreve no `.ods` rastreado.**

- `tests/smoke_test_roundtrip.py` — o round-trip em lógica pura, contra a **gramática do carregador do SAGE**
  (`tests/gramatica_sage.py`): cada defeito de perda de dado listado acima é um caso.
- `tests/smoke_test_exportacao.py` — os defeitos de exportação do parecer de 21/12/2026: quebra de linha em
  valor, Origem fora da pasta de destino, `.bak` de várias gerações e código desconhecido na coluna "Gera".
- `tests/smoke_test_consistencia.py` — a versão da macro bate com o README e o CHANGELOG, e o `AGENTS.md` é
  cópia do `CLAUDE.md`.
- `tests/teste_uno_volume.py` — base sintética de ~50 mil blocos pelo LibreOffice real: confere
  contagem e conteúdo exportado e mede o tempo de importação e exportação contra um limite folgado.
  Também usa cópia descartável do `.ods`.
- `tests/teste_uno_roundtrip_perdas.py` — o mesmo no LibreOffice real: valores que o Calc poderia interpretar
  (fórmula, número, data, texto longo) saem intactos, aba de base anterior é esvaziada, `grcmp .dat` não
  sobrescreve a aba `grcmp`, exportação parcial não trunca arquivo compartilhado e exportar duas vezes dá os
  mesmos bytes. Confere também a listra zebrada célula a célula.

Tudo isso roda sozinho no GitHub Actions a cada push/PR — inclusive uma checagem que
reprova quem editar o `ImportadorSAGE.py` e esquecer o `sync_macro.py inject`, e o lint
(`ruff check .`, com as regras de `ruff.toml`).

## Contato

- **Victor Bonesi**
- Dúvidas, bugs ou sugestões: abra uma [issue no GitHub](https://github.com/vbonesi/SageBonis/issues)

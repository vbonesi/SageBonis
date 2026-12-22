# Auditoria — 28/10/2026

Base: `a023f920cb91caf1d0594cbef03ed539352a995a`, igual ao `main` publicado
na abertura (hash depois da reescrita do histórico de 21/12/2026; o código é o mesmo). Escopo: import/export `.dat` e edição em massa da trilha Simples.

**Quatro de quatro suítes passaram:** parser, round-trip puro e dois round-trips
com UNO real e LibreOffice do sistema, em cópia isolada. A macro embutida no ODS
era idêntica a `ImportadorSAGE.py` nessa revisão. Não surgiu novo defeito funcional
no escopo testado. Todos os exemplos usados foram sintéticos.

## Retomada

- Manter a fonte da macro e a cópia embutida sincronizadas, com `sync_macro.py
  status` e as quatro suítes antes de publicar uma mudança funcional.
- Não interpretar este resultado como homologação de alterações posteriores:
  uma nova frente já modificava a macro/ODS durante a preparação deste registro.
- A fonte técnica é este repositório. Questões de histórico/armazenamento privado
  permanecem na nota pessoal e não foram encerradas por esses testes.

Nenhum arquivo de dados real, artefato cifrado ou histórico externo foi aberto
ou alterado. Logs da auditoria permanecem privados. A publicação deste documento
não inclui as modificações funcionais de outra frente.

## Atualização posterior

- Removido o fallback de leitura de `parse_dat_file` que nunca executava (`latin-1`
  decodifica qualquer byte). Macro reinjetada no `.ods`; `sync_macro.py status` OK e as
  quatro suítes aprovadas após a mudança.

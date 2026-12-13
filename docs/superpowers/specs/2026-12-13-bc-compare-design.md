# BC Compare — Design

Data: 2026-12-13
Esboços de tela aprovados: https://claude.ai/artifact/XNgpJH7FxJWun5JRTd3uQf

## Intenção

A equipe usava o Litera para comparar versões de documentos Word (contrato
revisado × versão nova, templates × templates) e enviar a versão marcada
("redline") para terceiros. O BC Compare substitui esse uso: um programa
leve, visual e fácil, distribuído pelo próprio usuário à equipe.

O resultado que importa é o **.docx com controle de alterações real do Word**,
que o destinatário abre no Word e pode aceitar/rejeitar. A tela lado a lado
serve para a equipe revisar antes de enviar.

## Objetivos

1. Comparar dois .docx (Original × Modificado) e mostrar as diferenças lado a
   lado, com rolagem sincronizada.
2. Lista de alterações à esquerda, filtrável por tipo (Inserida, Removida,
   Movida, Numeração) e com busca; clicar numa alteração rola os dois lados até
   ela e a destaca.
3. Detectar bem os casos típicos de contrato:
   - alteração de palavras dentro de um parágrafo (diff por palavra);
   - parágrafos/cláusulas inseridas e removidas;
   - parágrafos movidos de lugar;
   - mudança de número de cláusula (inclusive numeração automática do Word).
4. Visão "Redline": prévia de como ficará o Word exportado + resumo com
   contagem por tipo.
5. Exportar redline .docx com controle de alterações (w:ins, w:del,
   w:moveFrom/w:moveTo), autor configurável (padrão "BC Compare"), data/hora
   atual.
6. **Comentários:** o usuário seleciona um trecho na visão Redline (ou no lado
   Modificado), clica em "Comentar", escreve o texto; o comentário aparece na
   tela e vai para o .docx exportado como comentário nativo do Word (balão),
   com o mesmo autor configurado. Comentários podem ser editados/excluídos
   antes de exportar.
7. Tela inicial com duas áreas de arrastar-e-soltar (Original / Modificado),
   botão de inverter, botão Comparar, lista de comparações recentes (só nomes
   de arquivo).
8. Comparar também **cabeçalhos, rodapés e notas de rodapé** (e notas de fim),
   com as alterações marcadas no redline e listadas no painel (com indicação
   de onde estão: "Cabeçalho", "Rodapé", "Nota 3"...).
9. Aceitar **.doc** (Word antigo) e **.pdf** como entrada: o programa usa o
   Word instalado na máquina, em segundo plano, para converter o arquivo em
   .docx (numa pasta temporária local, apagada depois) e então compara
   normalmente. Sem Word instalado, mostra mensagem clara pedindo .docx.

## Não-objetivos (v1)

- Comparar caixas de texto e códigos de campo (são mantidos como estão no
  documento Modificado).
- Detectar alterações apenas de formatação (negrito, fonte etc.) — descartado
  explicitamente pelo usuário.
- Aceitar/rejeitar alterações dentro do programa (isso é feito no Word).
- Abrir .doc/.pdf sem o Word instalado; outros formatos (.odt, .rtf...).
- macOS/Linux como alvo de distribuição (o código pode rodar neles para
  desenvolvimento, mas o entregável é o .exe Windows).
- Comparar mais de dois documentos ao mesmo tempo.

## Anti-objetivos (seria falha mesmo funcionando)

- **Qualquer conteúdo de documento sair da máquina.** Sem rede, sem telemetria,
  sem verificação automática de atualização.
- Redline que o Word abre com erro / "conteúdo ilegível", ou que perde a
  formatação do documento Modificado.
- Instalação complicada: tem que ser um único .exe, dois cliques.

## Restrições

- Windows 10/11; usa o WebView2 (Edge) que já vem no sistema.
- Dependências de terceiros permitidas (aprovadas pelo usuário por questão de
  segurança): **lxml**, **pywebview**, **PyInstaller**. Tudo o mais é
  biblioteca padrão do Python (`difflib`, `zipfile`, etc.). Nenhuma outra
  dependência de runtime sem nova aprovação.
  Ferramentas só de teste (ex.: pytest) não entram no .exe e são aceitáveis.
- Versões de dependências fixadas (pinned, com hashes) no repositório.
- O .exe é gerado pelo GitHub Actions (runner Windows) a partir do repositório.
- .exe não assinado: o Windows mostra aviso do SmartScreen na 1ª execução.
  Assinatura digital fica para depois.
- Interface em português.

## Abordagens consideradas

| Abordagem | Prós | Contras |
|---|---|---|
| A. Web app 100% local no navegador | Sem instalação, multiplataforma | Usuário preferiu distribuir um programa |
| **B. Programa desktop (.exe) — escolhida** | Distribuição simples à equipe, offline | Aviso do SmartScreen sem certificado |
| C. Automação do "Comparar" do próprio Word | Fidelidade máxima | Exige Word, visual limitado |

Dentro de B: interface com **pywebview** (HTML/CSS/JS desenhado pelo Edge do
Windows) em vez de Tkinter puro, porque só assim dá o visual dos esboços e o
arrastar-e-soltar de arquivos. O usuário aceitou as três bibliotecas.

## Decisões do usuário

- Programa desktop Windows, distribuído como .exe.
- Saída: .docx com controle de alterações nativo.
- Layout e comportamento conforme os esboços (link acima).
- Bibliotecas: lxml, pywebview, PyInstaller.
- Função de adicionar comentários ao documento exportado.
- Cabeçalhos, rodapés e notas de rodapé entram na v1.
- Mudanças só de formatação: fora (descartado).
- .doc e .pdf: convertidos pelo Word da própria máquina (caminho A), sem nova
  biblioteca. Alternativa rejeitada: `pypdf` (só texto, sem resolver .doc,
  mais uma dependência).

## Decisões minhas (podem ser revistas)

- Cores no padrão Litera: azul sublinhado = inserido, vermelho riscado =
  removido, verde (duplo sublinhado / duplo riscado) = movido.
- Painel de alterações é só para navegação; sem coluna "Aceito".
- Renumeração de cláusulas aparece como tipo próprio ("Numeração") e não como
  inserção+remoção, para não poluir a lista.
- **O redline é construído sobre o documento Modificado** (mantém seus
  estilos, seções, cabeçalhos, rodapés e comentários já existentes); o texto
  removido é reinserido como `w:del`.
- **Numeração automática no redline:** por padrão, os números de cláusula
  automáticos são convertidos em texto no redline, para que "14." riscado /
  "15." inserido apareça (como no Litera). Opção na tela para desligar
  ("Manter numeração automática do Word").
- Tabelas na v1: comparadas linha a linha quando a estrutura bate; linha
  inteira inserida/removida marcada como inserção/remoção de linha da tabela;
  se a estrutura mudar muito, a tabela inteira é tratada como removida +
  inserida.
- Movimento: parágrafo removido num lugar e inserido em outro com texto
  ≥ 90% igual (normalizado) é "Movido"; diferenças menores dentro dele são
  marcadas por palavra.

## Arquitetura (orientação para quem for construir)

```
bc_compare/
  docx_reader.py    # .docx -> modelo: parágrafos, runs (texto+formatação), tabelas,
                    #   número calculado de cada parágrafo numerado (numbering.xml);
                    #   também header*.xml, footer*.xml, footnotes.xml, endnotes.xml
  numbering.py      # resolve numeração automática (decimal, letras, romanos, "%1.%2.")
  differ.py         # alinhamento de parágrafos + diff por palavra + detecção de movidos
                    #   -> lista de Alterações (tipo, local, trecho original/novo, ids)
  redline_writer.py # gera o .docx: Modificado + w:ins/w:del/w:moveFrom/w:moveTo
                    #   + comentários (comments.xml, commentRangeStart/End, rels, content types)
  render.py         # modelo + alterações -> HTML dos painéis (com ids para navegação)
  convert.py        # .doc/.pdf -> .docx via Word (automação COM chamada por PowerShell,
                    #   sem pywin32); só Windows; timeout e limpeza do temporário
  app.py            # pywebview: janela, API Python <-> JS, diálogos de arquivo
  ui/               # index.html, app.css, app.js (sem CDN; fontes do sistema ou empacotadas)
tests/              # pytest; .docx de teste gerados em código
.github/workflows/build.yml  # Windows runner, PyInstaller --onefile --windowed, artefato .exe
requirements.txt / requirements-dev.txt (pinned com hashes)
```

Pontos de atenção:
- Núcleo (`docx_reader`, `numbering`, `differ`, `redline_writer`) não depende
  da interface e é testável sozinho, inclusive por linha de comando
  (`python -m bc_compare original.docx modificado.docx -o redline.docx`).
- O redline gerado deve ser validado nos testes: XML bem-formado, partes e
  relacionamentos corretos; se possível, abrir/converter com LibreOffice no
  CI como verificação extra de que o arquivo é legível.
- A UI não carrega nada da internet (sem CDN, sem Google Fonts).
- "Recentes" guarda só nomes/caminhos em arquivo local do usuário (%APPDATA%),
  nunca conteúdo.

## Deixado para quem construir

- Algoritmo exato de alinhamento de parágrafos e limiares de similaridade
  (respeitando o ≥ 90% para movido como ponto de partida).
- Tokenização de palavras (pontuação, espaços, números).
- Detalhes visuais finos fiéis aos esboços.
- Como lidar com documentos muito grandes (desempenho), desde que um contrato
  típico (~50–100 páginas) compare em poucos segundos.

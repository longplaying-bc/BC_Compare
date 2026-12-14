# BC Compare

Compara dois contratos em Word e gera um arquivo **.docx com as alterações marcadas como "Controle de Alterações" do próprio Word** (inserções, exclusões, movimentações e comentários). Tudo roda no seu computador.

![Tela inicial](docs/screenshots/1-inicio.png)

## Para quem usa (advogados)

### O que o programa faz

- Você escolhe o contrato **original** e o **modificado**.
- O programa mostra os dois lado a lado, com as diferenças destacadas, e uma **lista de alterações** para navegar de uma em uma.
- São comparados o corpo do texto, as tabelas, os **cabeçalhos e rodapés** e as **notas de rodapé e de fim**. Imagens, gráficos, símbolos (como caixas de seleção ☐/☒) e equações também são comparados: uma imagem trocada aparece como alteração.
- A aba **Redline** mostra o documento único com tudo marcado: inserções em azul sublinhado, exclusões em vermelho riscado e trechos movidos em verde com sublinhado/risco duplo.
- Você exporta um arquivo .docx que, aberto no Word, tem alterações reais: dá para **Aceitar** ou **Rejeitar** cada uma, como em qualquer revisão.

![Lado a lado](docs/screenshots/2-lado-a-lado.png)

![Redline](docs/screenshots/3-redline.png)

### Como baixar

- **Por enquanto:** na página do projeto no GitHub, abra a aba **Actions**, clique na execução mais recente com marca verde e baixe o arquivo **BC-Compare-windows** (é um .zip; extraia e use o `BC Compare.exe`).
- **Quando houver uma versão publicada:** baixe o `BC Compare.exe` na seção **Releases**.

Não há instalação: basta dar dois cliques no `BC Compare.exe`.

### Aviso do Windows (SmartScreen)

Como o programa não é assinado digitalmente, o Windows pode mostrar "O Windows protegeu o computador". Clique em **Mais informações** e depois em **Executar assim mesmo**. Isso só é necessário na primeira vez.

### Como usar

1. **Arraste** o contrato original e o modificado para as duas áreas da tela inicial (ou clique nelas para escolher o arquivo).
2. Clique em **Comparar**.
3. Navegue pela **lista de alterações**; clicar em um item leva ao trecho correspondente.
4. Use a aba **Redline** para ver o documento único com as marcas.
5. Se quiser, selecione um trecho do texto e clique em **Comentar** para escrever um comentário; ele vira um comentário do Word no arquivo exportado. Defina também o **nome do autor** que aparecerá nas alterações (padrão: "BC Compare") e se quer **manter a numeração automática** do Word (por padrão ela é convertida em texto para que a comparação fique exata).
6. Clique em **Exportar** e abra o arquivo no Word.

Só é possível comentar trechos do corpo e das notas de rodapé/fim; cabeçalhos e rodapés são comparados mas não aceitam comentários.

### Formatos aceitos

- **.docx**: funciona sem nada além do programa.
- **.doc** e **.pdf**: o programa usa o **Microsoft Word instalado** no seu computador para converter o arquivo antes de comparar. Sem o Word, só é possível usar .docx. (Conversão de PDF depende da qualidade do PDF; PDFs escaneados não funcionam.) Arquivos protegidos por senha precisam ter a senha removida no Word antes.

### Privacidade

Nenhum documento sai do seu computador. O programa **não usa a internet**: não envia dados, não tem telemetria, não verifica atualizações e não carrega nada de sites. As cópias convertidas de .doc/.pdf ficam numa pasta temporária que é apagada assim que os documentos são lidos.

### Limitações

- **Mudanças só de formatação** (negrito, fonte, tamanho, cor etc.) **não são detectadas**.
- **Caixas de texto** e **códigos de campo** (por exemplo, sumário e referências cruzadas automáticas) não são comparados.
- Só é possível comentar trechos do corpo e das notas de rodapé/fim; cabeçalhos e rodapés são comparados mas não aceitam comentários.
- Documentos que já têm alterações controladas (por exemplo, revisões pendentes da outra parte) são lidos como se todas tivessem sido aceitas.
- Listas com numeração que o programa não reproduz (por exemplo, por extenso: "Primeiro", "Segundo") ficam com a numeração automática do Word no arquivo exportado, e uma mudança só de número nelas não é listada.

### Checklist de teste no Windows

Para fazer uma vez, num computador Windows com Word instalado:

- [ ] Abrir o `BC Compare.exe` (aparece o aviso do SmartScreen; "Mais informações → Executar assim mesmo").
- [ ] Arrastar dois arquivos .docx para as áreas da tela inicial.
- [ ] Clicar nas áreas e escolher arquivos pelos diálogos de arquivo; testar também o diálogo de salvar na exportação.
- [ ] Comparar um contrato real (dezenas de páginas) e conferir a lista de alterações.
- [ ] Exportar e abrir o arquivo no Word, sem mensagem de erro ou de "arquivo corrompido".
- [ ] No arquivo exportado, **Aceitar todas as alterações** resulta na versão nova; **Rejeitar todas** resulta na versão original.
- [ ] Os comentários aparecem no painel de comentários do Word.
- [ ] Um arquivo .doc e um .pdf são convertidos e comparados.
- [ ] Parágrafo apagado imediatamente antes de uma tabela e parágrafo apagado no fim do documento: exportar, abrir no Word e conferir.
- [ ] Documento com alterações controladas pendentes da outra parte (inclusive uma cláusula numerada inteira e uma linha de tabela apagadas): a comparação usa a versão com tudo aceito; conferir Aceitar/Rejeitar todas no arquivo exportado.
- [ ] Numeração jurídica (isLgl, por exemplo "ARTIGO I" com subitens "1.01"): os números convertidos em texto conferem com os do Word.
- [ ] Tabela dentro de controle de conteúdo (seção repetitiva): uma mudança de valor aparece e Rejeitar todas volta ao valor original.
- [ ] Imagens: uma imagem apagada volta com Rejeitar todas; uma imagem trocada aparece como alteração. Uma equação alterada também.
- [ ] Um .doc protegido por senha mostra a mensagem de senha (sem travar e sem deixar o Word aberto no Gerenciador de Tarefas).

## Para quem desenvolve

### Dependências e por quê

| Pacote | Para quê |
|---|---|
| `lxml` | ler e escrever o XML interno dos .docx |
| `pywebview` | janela do programa (usa o WebView2 do Windows) |
| dependências do pywebview no Windows: `pythonnet`, `clr-loader`, `cffi`, `pycparser`, `bottle`, `proxy-tools`, `typing-extensions` | exigidas pelo pywebview |
| `pyinstaller` (**só para gerar o .exe**) | empacotar tudo em um único .exe; fica em `requirements-build.txt`, fora do pacote final |
| `pytest` (**só para testes**) | testes automatizados (`requirements-dev.txt`) |

O resto usa apenas a biblioteca padrão do Python. Versões fixadas com hashes e instaladas com `pip install --require-hashes`. Os arquivos `.txt` são gerados com `uv pip compile --generate-hashes` a partir dos `.in`.

### Rodar a partir do código

```
python -m venv .venv
.venv\Scripts\activate
pip install --require-hashes -r requirements.txt
python -m bc_compare.app
```

### Linha de comando

```
python -m bc_compare ORIGINAL MODIFICADO -o SAIDA.docx [--autor NOME] [--manter-numeracao]
```

### Testes

```
pip install --require-hashes -r requirements-dev.txt
python -m pytest -q
```

Um teste usa o LibreOffice (`soffice`) para verificar que o arquivo exportado abre; ele é ignorado se não estiver instalado.

### Gerar o .exe

```
pip install --require-hashes -r requirements.txt -r requirements-build.txt
pyinstaller bc_compare.spec
```

O resultado fica em `dist/BC Compare.exe`. O GitHub Actions (`.github/workflows/build.yml`) roda os testes e gera o .exe a cada push; ao criar uma tag `vX.Y.Z`, publica também um Release com o .exe.

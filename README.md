# Conversor SUPRA

Aplicação local em Streamlit para validar arquivos Excel e CSV, conferir os lançamentos e exportar planilhas XLSX. O ZIP de execução contém as planilhas aprovadas e um relatório JSON por arquivo.

## Abrir no Windows

1. Use Python 3.11 ou superior de 64 bits. Para Windows em Intel ou AMD, use Python 3.12 x64.
2. Extraia todo o ZIP para uma pasta e execute `INICIAR_WINDOWS.bat`. A instalação das dependências requer acesso à internet. O aplicativo abre em `http://127.0.0.1:8501`.
3. Envie um ou mais arquivos `.xlsx`, `.xls` ou `.csv`. Selecione a aba de cada Excel. Para CSV, deixe a detecção automática ou escolha o separador.
4. Clique em **Validar e converter**, confira a prévia e os totais, depois baixe o ZIP. Se houver arquivos com erro, os demais ainda podem ser exportados. O relatório inclui todos os arquivos.
5. Encerre com **Ctrl+C** no terminal. Os arquivos enviados e os resultados ficam em memória durante o uso. O download é salvo onde seu navegador indicar.

Se a mensagem disser que nenhum Python foi encontrado, execute `python --version` em um terminal novo. Se o Windows oferecer a Microsoft Store, instale o Python 3.12 de 64 bits pelo [site oficial](https://www.python.org/downloads/windows/) e abra o iniciador novamente. Se você já instalou o Python em um local personalizado, execute o iniciador no PowerShell com o caminho real:

```powershell
.\INICIAR_WINDOWS.bat "C:\caminho\para\python.exe"
```

Se a instalação falhar no pandas, abra o PowerShell na pasta do projeto e confira a arquitetura do ambiente e as versões visíveis no índice do pip:

```powershell
.\.venv\Scripts\python.exe -c "import struct, sys; print(sys.version.split()[0], struct.calcsize('P') * 8, 'bits')"
.\.venv\Scripts\python.exe -m pip index versions pandas
```

Se aparecer `32 bits`, instale Python de 64 bits, renomeie a pasta `.venv` e execute o iniciador novamente. Se já estiver em 64 bits e o pip ainda retornar `from versions: none`, confirme se o índice configurado disponibiliza o pandas para essa versão e arquitetura.

Para iniciar pelo terminal depois da primeira instalação:

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py --server.address 127.0.0.1
```

## Streamlit Community Cloud

Coloque `app.py`, `conversor.py`, `requirements.txt` e `.streamlit/config.toml` na raiz de um repositório no GitHub. No [Streamlit Community Cloud](https://share.streamlit.io/), crie o app usando a branch `main`, o arquivo `app.py` e Python 3.12 nas opções avançadas. Em **Settings → Sharing**, confira a visibilidade escolhida para o app.

Use um arquivo sintético para validar o primeiro upload, a conversão e o download. A hospedagem processa os arquivos enviados no servidor do Streamlit.

## Regras de conversão

- Use a primeira linha para os cabeçalhos. A aplicação aplica `strip().lower()` aos cabeçalhos, detecta nomes duplicados e aponta colunas sem cabeçalho que contêm dados.
- O arquivo exportado segue exatamente o leiaute SUPRA de referência, nesta ordem: `DATA`, `DESCRIÇÃO`, `NR. DOC`, `VALOR`, `DESCONTO` e `JUROS`. As seis colunas correspondentes precisam existir na origem. Data, descrição e valor são obrigatórios em cada lançamento; documento vazio gera aviso.
- A saída contém somente as seis colunas do leiaute SUPRA. Colunas adicionais da origem não são copiadas para a planilha final. `VALOR` vem de `V. Pagamento`, `DESCONTO` de `V. Desconto` e `JUROS` de `V. Multa Atraso`.
- Datas aceitam células de data do Excel e texto nos formatos `DD/MM/AAAA` ou `AAAA-MM-DD`, com horário opcional `HH:MM:SS`. Valores monetários aceitam números com precisão de centavos e texto como `1234,56`, `1.234,56` ou `1234.56`. Em texto, `1.234` representa mil duzentos e trinta e quatro.
- Documentos numéricos são gravados como número, como no arquivo-modelo. Documentos que já são texto continuam como texto. Zeros significativos representados por máscara numérica simples do Excel, como `000000`, são preservados como texto.
- Linhas vazias são ignoradas. O totalizador da última linha é separado quando data, descrição e documento estão vazios, há pelo menos duas somas preenchidas incluindo `valor` e os totais conciliam com as linhas anteriores. Quando a origem calcula o rodapé com precisão interna maior do que a exibida nas linhas, é aceito apenas um drift residual compatível com arredondamento para centavos e desde que a maioria dos totais não-zero ainda concilie exatamente. A linha é indicada no relatório. Candidatos que não conciliam passam pela validação de lançamento.
- Duplicidade é avaliada dentro de cada arquivo pelos campos convertidos do leiaute, incluindo `vl.total` quando presente. As linhas são sinalizadas e mantidas.
- A exportação XLSX cria uma única aba `Sheet1`, com os seis cabeçalhos em maiúsculas, negrito, centralizados e com borda fina, seguindo o arquivo-modelo. Datas usam o formato `YYYY-MM-DD HH:MM:SS`. Fórmulas XLSX sem resultado salvo bloqueiam a conversão. Cada planilha é relida para conferir cabeçalhos, linhas, valores e totais antes de entrar no ZIP.
- O relatório indica erros, avisos, totais, posição do totalizador, linhas sem documento, colunas vazias omitidas e grupos duplicados. A prévia mostra até 50 linhas por arquivo.

## Testes

Após instalar as dependências, execute na pasta extraída:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Para repetir o teste opcional no navegador, deixe a aplicação aberta e execute em outro terminal:

```powershell
.\.venv\Scripts\python.exe -m pip install playwright
.\.venv\Scripts\python.exe -m playwright install chromium
.\.venv\Scripts\python.exe tests/verificar_interface.py
```

O teste de navegador usa arquivos sintéticos por padrão. Para incluir um Excel próprio, acrescente `--excel "caminho.xlsx" --aba "Nome da aba" --linhas 300` e ajuste a contagem esperada.

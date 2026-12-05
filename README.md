# Conexão Impacto MR

Aplicativo para converter arquivos e cruzar diferentes bases de dados.

## Como usar

1. Inicie o sistema de uma das seguintes formas:
   - Execute `python src\main.py` a partir da pasta do projeto; ou
   - Abra `dist\Conexao_Impacto_MR.exe`, depois que o executável tiver sido
     gerado.
2. O sistema cria as pastas de trabalho que ainda não existem, sem apagar
   arquivos existentes.
3. Clique em **Conversões**, escolha **Word para Excel**,
   **Excel (97-2003) para Excel (Novo)**, **PDF para Excel** ou
   **Csv para Excel** na janela que será aberta e confirme a conversão. A
   conversão de PDF reconhece
   formulários de consumo de antimicrobianos com texto selecionável.
4. Selecione um ou mais arquivos do formato escolhido. O processamento começa
   automaticamente assim que você confirmar a seleção no botão **Abrir**. O
   seletor permite visualizar arquivos Word (`.docx`), Excel (`.xlsx`),
   Excel (xls), PDF e CSV. Word e CSV são salvos em uma subpasta `xlsx`; Excel
   (xls) é salvo na pasta dos arquivos selecionados. PDFs convertidos são
   salvos em uma subpasta `xlsx`.
5. Clique em **Gerar Base Final**:
   - Selecione um ou mais arquivos Excel (`.xlsx`) para a Base A.
   - Selecione um ou mais arquivos Excel (`.xlsx`) para a Base B. Marque os
     pares de colunas que identificam os mesmos registros; é possível adicionar
     mais de um critério. Os seletores abrem inicialmente nas pastas conhecidas
     nesta sessão.
   - Escolha o modo de cruzamento: **Exato** mantém a comparação atual de
     valores normalizados; **Linkage** sugere até três valores semelhantes com
     score mínimo de 80% para revisão por caixas de seleção no aplicativo.
     Somente sugestões aprovadas são usadas; as demais continuam em
     `REGISTROS_NAO_ENCONTRADOS`.
   - Escolha a pasta onde deseja salvar a base final. O seletor abre
     inicialmente na pasta `Saida`.
6. Os arquivos e abas podem ser cruzados por mês quando houver correspondência
   mensal. Cada coluna escolhida precisa existir nos arquivos e abas usados.
   Quando houver uma única Base B consolidada, sem aba mensal, e nem todos os
   períodos da Base A tiverem correspondência, os arquivos da Base A são
   combinados e cruzados com essa base em uma aba `CRUZAMENTO`.
7. O resultado é salvo na pasta escolhida com o nome
   `Cruzamento_Bases_DD_MM_YYYY.xlsx` (data atual), com uma aba por período ou
   uma aba consolidada `CRUZAMENTO`. Todos os registros da Base B aparecem nas
   abas de cruzamento; os que não tiverem correspondência na Base A ficam com
   os dados dessa base em branco e também são listados na aba
   `REGISTROS_NAO_ENCONTRADOS`.

## Estrutura de pastas

```text
src\
  main.py                                Inicializador de desenvolvimento/PyInstaller
  cultura_epimed\
    ui\                                  Interface gráfica
    services\                            Conversão, pastas e cruzamento
    domain\                              Regras e estruturas de domínio
    assets\                              Recursos visuais do aplicativo
    epimed_culture_system.py             Fachada EpimedCultureSystem
```

As classes ficam agrupadas por responsabilidade dentro do pacote
`cultura_epimed`; não é necessário criar uma pasta para cada classe.

## Pastas de dados

```text
Culturas\             Planilha de Cultura no formato .xlsx
Dados_Epimed\         Relatórios do Epimed no formato .docx
Dados_Epimed\xlsx\    Arquivos convertidos pelo sistema
Saida\                Base final gerada pelo sistema
```

## Atenção

- A tela de abertura usa o logo oficial do
  [Projeto Impacto MR](https://www.bp.org.br/institucional/impacto-social/projetos-proadi-sus/trienio-2024-2026/impacto-mr).
- Para executar pelo módulo instalado, use `python -m pip install -e .` e
  depois `conexao-impacto-mr`. O comando anterior `cultura-epimed` permanece
  disponível como compatibilidade. Para executar diretamente o código-fonte, use
  `python src\main.py`.
- Para gerar o executável, instale os extras necessários com
  `python -m pip install -e ".[xls,build]"` e execute:

  ```powershell
  pyinstaller --onefile --windowed --name Conexao_Impacto_MR --icon "src\cultura_epimed\assets\cultura-epimed.ico" --add-data "src\cultura_epimed\assets\logo-impacto-mr.png;assets" --add-data "src\cultura_epimed\assets\banner-conexao.png;assets" --add-data "src\cultura_epimed\assets\cultura-epimed.ico;assets" src\main.py
  ```
- O extra `xls` instala `xlrd`, necessário para conversão de arquivos XLS.
- Na conversão de XLS, o sistema detecta o formato real do arquivo e mantém
  todas as abas. Isso também aceita arquivos XLSX identificados incorretamente
  com a extensão `.xls`. Se a primeira linha produzir colunas `Unnamed`, o
  conversor usa a segunda linha como cabeçalho.
- Na leitura das planilhas das Bases A e B, o sistema compara cabeçalhos
  na primeira e na segunda linha e usa a linha com mais nomes de coluna
  reconhecidos. Isso permite abas com cabeçalhos logo na primeira linha ou
  abaixo de um título. Se ainda houver colunas `Unnamed` na planilha de
  Base A, a leitura é interrompida e o sistema solicita a correção manual do
  cabeçalho, informando o arquivo e a aba.
- Se um arquivo da Base B parecer não ter cabeçalho, o sistema infere os nomes
  quando ao menos outro arquivo selecionado tem cabeçalho e a mesma quantidade
  de colunas. Os arquivos com cabeçalho precisam ter os mesmos nomes de coluna;
  para inferir um arquivo sem cabeçalho, também precisam estar na mesma ordem.
  Estruturas diferentes são informadas antes de gerar a base.
- A conversão de PDF reconhece formulários de consumo de antimicrobianos com
  texto selecionável. PDFs escaneados ou de outros formatos não são
  convertidos automaticamente. A apresentação é preenchida como
  `Não informada`, pois não consta no formulário; o consumo em gramas é
  incluído na coluna `Descrição`.
- Na conversão de Word, documentos com tabelas de texto continuam usando o
  conversor atual. Se não houver tabela com texto, imagens incorporadas são
  processadas localmente pelo Tesseract OCR. Em relatórios com a tabela
  `Paciente` / `Atendimento hospitalar`, o XLSX mantém esses dois campos em
  colunas, remove os cabeçalhos repetidos e alguns textos de interface e limpa
  pontuação reconhecida nas bordas dos campos. Linhas incompletas são mantidas
  para revisão; identificadores ausentes ou com tamanho inesperado recebem
  uma segunda tentativa de OCR numérico em um recorte ampliado da linha. Para
  imagens sem esse formato reconhecido, o XLSX lista cada linha de OCR com
  imagem e confiança. Instale o Tesseract OCR no Windows e deixe-o no `PATH`.
  Os modelos de idioma `por` e `eng` são recomendados para documentos em
  português; revise os dados reconhecidos antes de usá-los, pois a precisão
  depende da qualidade das imagens.
- Na conversão em lote de documentos Word, se a primeira linha de um arquivo
  parecer conter dados em vez de cabeçalhos, o sistema copia o esquema dos
  outros arquivos somente quando eles têm cabeçalhos idênticos e a primeira
  linha tem a mesma quantidade de colunas. O arquivo é reprocessado para
  inserir o cabeçalho sem perder os dados; se não houver um esquema único e
  compatível, a conversão informa o erro.
- Todos os pares de colunas selecionados precisam existir nos arquivos e abas
  correspondentes das Bases A e B. Quando houver mais de um par, todos os
  valores escolhidos precisam coincidir para que os registros sejam cruzados.
  No modo Linkage, o primeiro par é usado para sugerir nomes semelhantes; os
  demais pares precisam coincidir exatamente.
- Os campos com nomes padronizados na Base A precisam ter cabeçalhos
  consistentes entre os arquivos selecionados.
- Cada período/aba da Base A precisa ter um arquivo ou uma aba correspondente
  na Base B entre os arquivos selecionados.
- Ao usar o executável, as pastas de trabalho serão criadas ao lado do arquivo
  `Conexao_Impacto_MR.exe`.

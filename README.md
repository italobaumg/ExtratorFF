# ExtratorFF

Aplicativo desktop em Python que extrai rubricas mensais de fichas financeiras em PDF e gera planilhas Excel editáveis para instruir cálculos do valor da causa e de liquidação ou execução.

## Contexto

No contencioso de servidores da Universidade Federal de Santa Catarina (UFSC), ações que discutem diferenças remuneratórias costumam exigir o levantamento de rubricas pagas ao longo de vários anos. A conferência começa pela identificação dos valores registrados em cada competência, como vencimento básico e adicional de insalubridade.

O ExtratorFF automatiza essa etapa. O usuário seleciona os PDFs, informa o período e lista as rubricas de interesse. O programa reúne os valores encontrados mês a mês, preserva as competências registradas na ficha e gera um arquivo `.xlsx` por PDF. A planilha pode ser editada e usada como base para a memória de cálculo. Todo o processamento ocorre localmente.

![Interface do ExtratorFF com campos para PDFs, período, rubricas, orientação e pasta de saída](docs/interface.png)

## Executar no Windows

Na pasta do projeto, execute no PowerShell.

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

O aplicativo usa PySide6 para a interface, pdfplumber para ler os PDFs e openpyxl para gerar as planilhas.

## Reproduzir o exemplo

1. Adicione a [ficha financeira de demonstração](exemplos/ficha_financeira_sem_nome_e_siape.pdf).
2. Informe o período de `01/2020` a `01/2024`.
3. Insira `VENCIMENTO BASICO` e `ADICIONAL DE INSALUBRIDADE`, um por linha.
4. Escolha a orientação **Vertical**, selecione a pasta de saída e clique em **Gerar .xlsx**.

A [planilha de exemplo](exemplos/rubricas_2020-01_a_2024-01.xlsx) contém 49 competências mensais. No formato vertical, as competências ficam nas linhas e as rubricas nas colunas. No formato horizontal, as competências ficam nas colunas e as rubricas nas linhas.

## Gerar executável no Windows

```powershell
.\.venv\Scripts\python.exe -m pip install pyinstaller
.\.venv\Scripts\python.exe -m PyInstaller --onefile --noconsole --name ExtratorFF main.py
```

O executável é gerado em `dist/ExtratorFF.exe`.

## Limitações

- O PDF precisa conter texto selecionável. A leitura depende da posição das colunas e dos cabeçalhos reconhecidos. O terceiro formato semestral ainda não foi validado.
- A busca por rubricas usa correspondência parcial. Termos genéricos podem incluir mais de uma rubrica.
- Páginas sem cabeçalhos ou limite de proventos reconhecidos geram avisos. Competências sem leitura confirmada ficam em branco.
- Confira a planilha com o PDF original antes de usá-la em cálculos judiciais. O exemplo cobre a extração e a exportação no formato da ficha fornecida. A interface e o executável no Windows ainda precisam de validação.

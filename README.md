# AutoDieselProject

Automação em Python para transferir transações de abastecimento para registos diários de gasóleo e AdBlue em Excel. O projeto foi desenvolvido para reduzir o trabalho manual de registo numa empresa.

## Funcionalidades

- Conversão de `Transactions.xls` para `Transactions.xlsx` através do Microsoft Excel.
- Separação das transações por artigo (Diesel e AdBlue).
- Extração de data/hora, matrícula, quilometragem e quantidade.
- Agrupamento de abastecimentos consecutivos de gasóleo da mesma viatura.
- Preenchimento de folhas de registo com células unidas e linhas reservadas.

## Tecnologias

Python, openpyxl, pywin32, Microsoft Excel e PyInstaller.

## Instalação

Requer Windows, Python 3 e Microsoft Excel instalado para a conversão de ficheiros XLS.

```powershell
git clone https://github.com/Werzaide/AutoDieselProject.git
cd AutoDieselProject
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Utilização

Define a pasta de trabalho da tua instalação (exemplo fictício):

```powershell
$env:AUTODIESEL_BASE_DIR = "C:\Registos"
.\.venv\Scripts\python.exe src\auto.py
```

A pasta deve conter `Transactions.xls` ou `Transactions.xlsx` e as folhas de destino nas subpastas mensais descritas em [docs/WORKBOOKS.md](docs/WORKBOOKS.md). Os caminhos reais da empresa não são necessários no código.

**Atenção:** a aplicação altera diretamente as folhas Excel existentes e pode substituir o XLSX convertido. Trabalha primeiro com cópias de teste, fecha as folhas abertas e confirma os resultados antes de usar registos reais. O código está adaptado a um layout específico; não é um importador genérico.

## Estrutura

```text
AutoDieselProject/
├── src/
│   └── auto.py
├── docs/
│   └── WORKBOOKS.md
├── auto.spec
├── requirements.txt
├── requirements-build.txt
├── .gitignore
└── README.md
```

## Compilar o executável

A partir da raiz, em Windows:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\.venv\Scripts\python.exe -m PyInstaller auto.spec
```

O resultado fica em `dist/auto.exe`. As pastas geradas `build/` e `dist/` não são versionadas. O executável também necessita da variável de ambiente `AUTODIESEL_BASE_DIR` e dos ficheiros de trabalho.

## Limitações

A seleção de ficheiros de destino utiliza o mês e ano atuais. A origem deve conter apenas as transações que se pretende registar; o script não garante deduplicação de execuções ou filtragem automática por data. Os dados empresariais e os ficheiros Excel não devem ser publicados.

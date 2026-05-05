# 🏢 Conferência de ISS Retido — EMPRESA DEMO

> Ferramenta de auditoria fiscal automatizada para cruzamento de **ISS Retido** entre o Razão Contábil e os Pagamentos Financeiros.

---

## 📋 Sobre o Projeto

Este projeto automatiza a **conferência de ISS Retido** da entidade **EMPRESA DEMO**, cruzando:

- **Razão ISS** → Planilha contábil (sem senha) com todos os lançamentos de ISS do sistema.
- **PPB Financeiro** → Planilhas de pagamentos protegidas (`PPB*.xls`), pesquisadas recursivamente dentro da pasta `PAGAMENTOS FINANCEIRO`.

O relatório gerado (`Relatorio_Conferencia_ISS.xlsx`) aponta, para cada NF do Razão, se o pagamento de ISS foi localizado no financeiro, se há divergência de valor, ou se está faltando em alguma das pontas.

> ⚠️ **DADOS DE DEMONSTRAÇÃO**: Todos os arquivos `.xls`/`.xlsx` incluídos neste repositório contêm **dados fictícios** criados exclusivamente para fins de teste e demonstração. Nenhuma informação real de clientes, fornecedores ou valores está presente.

---

## 🗂️ Estrutura de Pastas

```
EMPRESA DEMO\
  ├── Conferencia-ISS.py          ← Script principal (Python)
  ├── ignorar_termos.txt          ← Filtros customizados pelo usuário
  ├── .gitignore
  ├── README.md
  │
  ├── RAZAO ISS\
  │     └── Razão.xlsx            ← Planilha do Razão ISS (sem senha) [FICTÍCIO]
  │
  └── PAGAMENTOS FINANCEIRO\
        ├── 01 PAGAMENTOS JANEIRO 2025\
        │     └── PPB_01_JAN_2025.xlsx    [FICTÍCIO, senha: senha_ficticia_2026]
        ├── 02 PAGAMENTOS FEVEREIRO 2025\
        │     └── PPB_02_FEV_2025.xlsx    [FICTÍCIO, senha: senha_ficticia_2026]
        └── ... (demais meses)
```

---

## ⚙️ Requisitos

### Python
- Python 3.9+
- Microsoft Excel instalado (necessário para leitura do Razão via `win32com`)

### Dependências

```bash
pip install pandas openpyxl xlrd msoffcrypto-tool pywin32
```

| Biblioteca | Uso |
|---|---|
| `pandas` | Manipulação de dados |
| `openpyxl` | Geração do relatório Excel |
| `xlrd` | Leitura dos PPBs descriptografados |
| `msoffcrypto-tool` | Descriptografia dos arquivos PPB (senha `senha_ficticia_2026`) |
| `pywin32` | Leitura do Razão ISS via Excel COM |
| `tkinter` | Interface gráfica (já inclusa no Python) |

---

## 🚀 Como Usar

### Executando via Python

```bash
cd "GRAFICA"
python Conferencia-ISS.py
```

### Executando via `.exe` (compilado)

Basta executar `GRAFICA_2026.exe` diretamente na pasta do projeto.
> O executável é gerado via PyInstaller e **não está incluído no repositório** (arquivo muito grande). Veja a seção [Compilação](#️-compilação) para gerá-lo.

### Fluxo de uso

1. A ferramenta abre uma barra de progresso e começa a ler o Razão ISS.
2. Um **popup de seleção de empresa** aparece com radiobuttons scrolláveis.
3. Após confirmar a empresa, os PPBs são processados e o cruzamento é feito.
4. O relatório `Relatorio_Conferencia_ISS.xlsx` é gerado na pasta raiz.

---

## 🔍 Lógica de Conferência

### Filtro de ISS

O script processa **apenas** lançamentos cujo Histórico contenha:

| Termo | Tipo |
|---|---|
| `ISS` | Genérico |
| `ISS NF` | Por Nota Fiscal |
| `ISS RPA` | Por RPA |
| `ISS PROPRIO` | Recolhimento próprio |
| `RETENCAO` / `RETENCAO ISS` | Retenção na fonte |
| `RETIDO` | Alternativo |

**Regra de Veto (Falsos Positivos)**: Termos como `PIS`, `COFINS`, `CSLL`, `INSS`, `IRRF`, `MATERIAL`, `COMISSAO` causam a **exclusão** da linha — exceto quando um termo forte de ISS (`ISS NF`, `ISS PROPRIO`) está presente (prioridade do ISS).

### Cruzamento em 3 Passos

```
PASSO 1 → Match Estrito: Nº NF (do histórico) + Nome do Fornecedor
PASSO 2 → Fallback: Nome + Valor Exato (apenas para lançamentos sem número no financeiro)
PASSO 3 → Último Recurso: Valor Exato (apenas para itens sem NF identificada)
```

### Status por Linha

| Status | Condição |
|---|---|
| ✅ OK | NF encontrada, diferença < R$ 0,02 |
| ⚠️ DIVERGÊNCIA | NF encontrada, mas valores divergem |
| ⚠️ FALTA NO FINAN | NF existe no Razão, mas não foi paga no financeiro |
| ⚠️ FALTA NO RAZÃO | ISS pago no financeiro, mas não lançado no Razão |

---

## 📊 Relatório Gerado

O arquivo `Relatorio_Conferencia_ISS.xlsx` contém 4 abas:

| Aba | Conteúdo |
|---|---|
| `Conferencia` | Resultado completo do cruzamento com Status |
| `Razao ISS` | Lançamentos extraídos do Razão |
| `Financeiro ISS` | Pagamentos de ISS extraídos dos PPBs |
| `ISS Sem Match` | Pagamentos do financeiro sem correspondência no Razão |

**Formatação Visual:**
- Cabeçalho azul (`#4F81BD`) com fonte branca
- Linhas alternadas (zebra) em `#DCE6F1`
- Status `✅ OK` → verde | Status `⚠️` → vermelho
- Formato contábil `R$` nas colunas de valor
- AutoFilter + Freeze na linha 1

---

## 🔧 Filtros Customizados (`ignorar_termos.txt`)

Para adicionar novos termos de bloqueio (falsos positivos) **sem precisar recompilar**:

```
# Arquivo ignorar_termos.txt
# Um termo por linha. Linhas começando com # são comentários.

NOME_DO_FORNECEDOR_INDESEJADO
OUTRO_TERMO
```

---

## 🏗️ Compilação

Para gerar o executável `.exe`:

```bash
pyinstaller --onefile --noconsole ^
  --hidden-import=win32timezone ^
  --name="Conferencia-ISS" ^
  Conferencia-ISS.py
```

O arquivo gerado estará em `dist\Conferencia-ISS.exe`. Mova-o para a pasta raiz do projeto.

---

## 🗺️ Mapa de Empresas (MAPA_FIRMAS)

O script normaliza automaticamente variantes de nomes encontradas nos PPBs:

| Variante no PPB | Nome Normalizado |
|---|---|
| `EMP SERV`, `EMP. SERV.` | `EMPRESA DE SERVICOS` |
| `ESCOLA A`, `ESCOLA ALFA` | `ESCOLA ALFA DEMO` |
| `CONSTRUTORA X` | `CONSTRUTORA DEMO` |
| `CLINICA B`, `CLINICA BETA` | `CLINICA BETA DEMO` |
| `COMERCIO Y` | `COMERCIO DEMO` |
| ... | ... |

---

## 📝 Licença

Projeto de uso interno. Dados de demonstração são 100% fictícios.

---

## 🤝 Contribuição

1. Faça um fork do repositório
2. Crie sua branch: `git checkout -b feature/minha-melhoria`
3. Commit: `git commit -m 'feat: descrição da melhoria'`
4. Push: `git push origin feature/minha-melhoria`
5. Abra um Pull Request

# ✅ RH Data Validator

Ferramenta desenvolvida em **Python e Streamlit** para validação preventiva da qualidade de bases de dados de **Recursos Humanos e Departamento Pessoal**.

O sistema analisa arquivos Excel ou CSV e identifica inconsistências cadastrais antes que os dados sejam utilizados em folha de pagamento, sistemas de RH, ERP, integrações ou processos de auditoria.

> **Versão atual: v0.1**

---

## 🎯 Objetivo

Bases de colaboradores frequentemente possuem problemas como:

- campos obrigatórios vazios;
- matrículas duplicadas;
- CPFs duplicados;
- datas inválidas;
- salários ausentes ou inconsistentes;
- status não padronizados;
- cadastros incompletos.

Quando esses problemas são identificados somente durante uma importação ou processamento, podem gerar retrabalho e falhas operacionais.

O **RH Data Validator** foi criado para atuar como uma etapa preventiva de validação.

---

# 🖥️ Demonstração

## 📊 Dashboard de Validação

Após a importação da base, o sistema executa automaticamente as regras de validação e apresenta os principais indicadores.

![Dashboard de Validação](assets/dashboard-validacao.png)

Entre os indicadores estão:

- registros analisados;
- registros sem inconsistências;
- registros com problemas;
- quantidade total de inconsistências;
- ocorrências críticas;
- ocorrências de atenção;
- score de qualidade da base;
- classificação geral.

---

# 📈 Resultado da Validação

O painel oferece uma visão executiva da qualidade da informação antes que a base seja utilizada em outros processos.

![Resultado da Validação](assets/resultado-validacao.png)

O objetivo não é apenas apontar erros, mas permitir que o profissional de RH identifique rapidamente **onde deve concentrar a revisão dos dados**.

---

# 🔎 Regras de Validação

A versão atual possui verificações para diferentes campos cadastrais.

## Matrícula

- matrícula não informada;
- matrícula duplicada.

## Nome

- nome não informado;
- nome duplicado.

Nomes duplicados são classificados como atenção porque pessoas diferentes podem possuir nomes iguais.

## CPF

- CPF não informado;
- quantidade incorreta de dígitos;
- CPF duplicado.

> Nesta versão, a análise de CPF verifica estrutura básica e duplicidade. O sistema não realiza validação matemática dos dígitos verificadores.

## Admissão

- data não informada;
- data inválida;
- data posterior à data de referência.

## Cargo

- cargo não informado.

## Setor

- setor não informado.

## Unidade

- unidade não informada.

## Salário

- salário não informado;
- valor não numérico;
- salário igual ou inferior a zero.

## Status

O sistema trabalha atualmente com os seguintes valores:

```text
Ativo
Desligado
Afastado
Férias
```

Valores fora desses padrões são sinalizados para revisão.

---

# 📊 Inconsistências por Regra

O sistema consolida os problemas encontrados e apresenta sua distribuição.

![Inconsistências por Regra](assets/inconsistencias-regras.png)

Isso permite identificar padrões como:

- grande quantidade de campos não preenchidos;
- duplicidades;
- problemas cadastrais recorrentes;
- campos que precisam de padronização;
- falhas na origem da informação.

---

# ⚠️ Central de Inconsistências

Além dos indicadores, cada problema identificado é apresentado individualmente.

![Central de Inconsistências](assets/central-inconsistencias.png)

O relatório informa:

| Informação | Finalidade |
|---|---|
| Linha Excel | Localização do registro |
| Matrícula | Identificação do colaborador |
| Nome | Colaborador |
| Campo | Campo que apresentou problema |
| Regra | Validação executada |
| Severidade | Criticidade |
| Valor Encontrado | Conteúdo original |
| Mensagem | Explicação da inconsistência |

---

# 🚦 Classificação das Ocorrências

As inconsistências são classificadas em dois níveis:

```text
🔴 Crítico
🟡 Atenção
```

### 🔴 Crítico

Utilizado para situações que normalmente impedem ou comprometem o uso adequado do registro.

Exemplos:

- matrícula ausente;
- matrícula duplicada;
- CPF ausente;
- CPF duplicado;
- data inválida;
- salário inválido;
- status inválido.

### 🟡 Atenção

Utilizado quando a situação precisa ser analisada, mas não significa necessariamente que o registro esteja incorreto.

Exemplos:

- nomes duplicados;
- admissão futura em relação à data de referência.

---

# 🎯 Score da Base

O sistema calcula um **score operacional de qualidade cadastral**, variando de:

```text
0 a 100 pontos
```

As ocorrências recebem pesos diferentes:

```text
Crítico = peso 2
Atenção = peso 1
```

A penalização é proporcional ao tamanho da base analisada.

A classificação utilizada atualmente é:

| Score | Classificação |
|---|---|
| 90 a 100 | 🟢 Excelente |
| 75 a 89 | 🟢 Boa |
| 50 a 74 | 🟡 Atenção |
| Abaixo de 50 | 🔴 Crítica |

> O score é um indicador operacional criado para facilitar a análise da qualidade cadastral. Não representa certificação técnica, contábil ou jurídica.

---

# ✅ Base Analisada

Após a validação, o sistema também apresenta a base completa acompanhada do resultado individual de cada registro.

![Base Analisada](assets/base-analisada.png)

São adicionadas informações como:

```text
Linha Excel
Qtd. Inconsistências
Status Validação
```

Cada registro pode ser classificado como:

```text
✅ OK
🟡 Atenção
🔴 Revisar
```

Isso facilita a identificação dos colaboradores que precisam de correção antes do processamento da base.

---

# 📥 Importação de Dados

O sistema aceita arquivos:

```text
.xlsx
.csv
```

A aplicação também disponibiliza uma **planilha modelo com dados fictícios**.

Essa planilha contém registros corretos e inconsistências inseridas propositalmente para demonstração das funcionalidades.

---

# 🧠 Tratamento de Dados

O projeto também trata situações comuns encontradas em arquivos provenientes de Excel e sistemas corporativos.

Por exemplo, valores que podem chegar como:

```text
1017
1017.0
```

são normalizados para evitar falsas divergências de matrícula.

O mesmo tratamento é utilizado para CPF.

Exemplos aceitos:

```text
10000000001
10000000001.0
100.000.000-01
```

A aplicação remove formatações e padroniza o conteúdo antes da análise.

---

# 🔄 Fluxo do Sistema

```text
Excel / CSV
      ↓
Leitura da base
      ↓
Validação das colunas obrigatórias
      ↓
Normalização dos dados
      ↓
Execução das regras
      ↓
Classificação das inconsistências
      ↓
Cálculo do score
      ↓
Dashboard
      ↓
Base analisada
      ↓
Relatório Excel
```

---

# 📊 Relatório de Validação em Excel

Ao final da análise, o usuário pode gerar automaticamente um relatório em Excel.

O arquivo possui as abas:

```text
Resumo
Inconsistencias
Resumo Regras
Base Analisada
```

O relatório recebe automaticamente:

- cabeçalhos formatados;
- filtros;
- congelamento da primeira linha;
- ajuste de largura das colunas;
- destaque visual de registros críticos;
- destaque de situações de atenção;
- identificação dos registros aprovados.

---

# 📄 Demonstração Completa

Uma versão em PDF da aplicação também está disponível:

[📄 Visualizar RH Data Validator em PDF](assets/rh-data-validator.pdf)

---

# 🛠️ Tecnologias

| Tecnologia | Utilização |
|---|---|
| Python | Regras de negócio |
| Streamlit | Interface web |
| Pandas | Tratamento e análise dos dados |
| NumPy | Apoio ao tratamento numérico |
| OpenPyXL | Geração e formatação do Excel |
| Git | Controle de versão |
| GitHub | Repositório e portfólio |

---

# 📂 Estrutura do Projeto

```text
RH-Data-Validator/
│
├── assets/
│   ├── dashboard-validacao.png
│   ├── resultado-validacao.png
│   ├── inconsistencias-regras.png
│   ├── central-inconsistencias.png
│   ├── base-analisada.png
│   └── rh-data-validator.pdf
│
├── app.py
├── README.md
├── requirements.txt
└── .gitignore
```

---

# ▶️ Como Executar

## 1. Clone o repositório

```bash
git clone https://github.com/JailtonDayvid38/RH-Data-Validator.git
```

## 2. Entre na pasta

```bash
cd RH-Data-Validator
```

## 3. Crie o ambiente virtual

```bash
python -m venv .venv
```

## 4. Ative o ambiente no Windows

```powershell
.\.venv\Scripts\Activate.ps1
```

## 5. Instale as dependências

```bash
pip install -r requirements.txt
```

## 6. Execute

```bash
python -m streamlit run app.py
```

A aplicação será disponibilizada normalmente em:

```text
http://localhost:8501
```

---

# 🔐 Segurança e Privacidade

Todos os registros utilizados para demonstração são fictícios.

Bases contendo dados reais de colaboradores não devem ser publicadas no GitHub.

Por esse motivo, arquivos:

```text
*.xlsx
*.csv
```

permanecem configurados no `.gitignore`.

---

# 💼 Aplicações Profissionais

O projeto pode servir como base para ferramentas de:

- saneamento cadastral;
- pré-validação de importações;
- auditoria de bases de RH;
- preparação para migração de sistemas;
- conferência antes do processamento da folha;
- implantação de sistemas de RH;
- integração entre sistemas;
- conferência de arquivos provenientes de ERP;
- preparação de dados para People Analytics.

---

# 🔌 Possível Aplicação em ERP

Uma evolução natural deste projeto seria utilizá-lo como uma camada de validação antes da integração com sistemas corporativos.

Exemplo:

```text
Base de RH
     ↓
RH Data Validator
     ↓
Correções
     ↓
Arquivo validado
     ↓
ERP / Sistema de RH
```

Isso pode reduzir erros antes do envio das informações para outros sistemas.

---

# 🚀 Roadmap

Possíveis evoluções:

- validação matemática do CPF;
- validação de PIS/NIS;
- validação de e-mail;
- validação de CEP;
- validação de datas de nascimento;
- regras configuráveis pelo usuário;
- identificação de salários fora de faixa;
- comparação entre duas bases;
- relatório de alterações;
- correção assistida;
- exportação somente dos registros válidos;
- exportação somente dos registros com erro;
- templates específicos para sistemas de RH;
- integração com banco de dados;
- integração via API;
- integração com ERP;
- histórico de validações;
- autenticação de usuários;
- dashboard histórico de qualidade cadastral.

---

# 👨‍💻 Autor

**Jailton Dayvid Silva de Morais**

Áreas relacionadas ao projeto:

`Recursos Humanos` • `Departamento Pessoal` • `Sistemas de RH` • `TOTVS RM` • `Python` • `Automação` • `Análise de Dados`

GitHub: **JailtonDayvid38**

---

# 🧩 Portfólio RH + Tecnologia

O **RH Data Validator** faz parte de uma série de projetos voltados à aplicação prática da tecnologia em Recursos Humanos.

### 🕒 RH Jornada Analyzer

Análise de jornadas e identificação de possíveis ocorrências de interjornada.

### 📊 RH People Analytics

Dashboard de indicadores de pessoas, movimentações, headcount, turnover e custos.

### 🛡️ RH Compliance Analyzer

Análise preventiva de riscos, prazos, PCD, aprendizagem e pendências de RH.

### ✅ RH Data Validator

Validação preventiva da qualidade cadastral de bases de colaboradores.

---

## 🎯 Proposta do portfólio

Demonstrar como conhecimento de **RH e Departamento Pessoal** pode ser combinado com:

```text
Programação
Automação
Análise de Dados
Sistemas
Regras de Negócio
```

para desenvolver soluções aplicáveis a problemas reais das organizações.
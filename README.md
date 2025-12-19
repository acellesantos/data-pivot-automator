# 📊 Service Data Pivot Automator

[![Python](https://img.shields.io/badge/Python-3.13-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![Pandas](https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![Excel](https://img.shields.io/badge/Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://xlsxwriter.readthedocs.io/)

> **Descrição:** Automação em Python desenvolvida para consolidar dados de serviços e valores entre múltiplos postos de atendimento, transformando dados brutos em relatórios gerenciais formatados.

## 🎯 Problema que o projeto resolve
A empresa recebia dados de faturamento de diversos postos em formatos variados (CSV, JSON e XLSX). A tarefa manual de unificar esses dados em uma tabela comparativa (Matriz) levava muito tempo e estava sujeita a erros de digitação e formatação.

## 🛠️ Funcionalidades
- **Leitura Inteligente:** Identifica e processa automaticamente arquivos `.csv`, `.json` e `.xlsx`.
- **Data Cleaning:** Normalização de strings, remoção de duplicatas e tratamento de valores monetários.
- **Pivot Table:** Gera uma matriz dinâmica de **Serviços vs. Postos**.
- **Relatório Profissional:** Exportação para Excel com cabeçalhos estilizados, larguras ajustadas e formatação de moeda (R$).

## 📁 Estrutura do Repositório
- `main.py`: Script principal de processamento.
- `requirements.txt`: Dependências do projeto.
- `.gitignore`: Proteção para não subir arquivos temporários ou dados sensíveis.

## ⚙️ Como executar
1. Instale as dependências:
   ```bash
   pip install -r requirements.txt
2. Coloque seu arquivo de dados na pasta raiz com o nome base definido nas constantes.
3. Execute o script:
    ```bash
    python main.py
---
<p align="center">
  Desenvolvido com ☕ e 🐍 por <b>Marcelle Santos</b><br>
</p>


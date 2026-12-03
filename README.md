# TCC — O Impacto da Inteligência Artificial no Desenvolvimento de Novos Programadores

Repositório com o script de apuração e análise estatística utilizado no Trabalho de Conclusão de Curso em **Engenharia de Computação** do Centro Universitário **Ibmec** (Rio de Janeiro, 2026).

- **Autor:** João Paulo Dopcke de Vasconcellos
- **Orientadora:** Profa. Dra. Talita Vieira Ribeiro
- **Tema:** Estudo experimental sobre o uso de IA generativa (Google Gemini) na aprendizagem de Programação Orientada a Objetos (POO) em Java.

---

## O que há neste repositório

- `analises_estatisticas.py`: script em Python que calcula e reproduz todas as métricas e testes estatísticos reportados nos Capítulos 3 e 4 da monografia, incluindo:
  - Estatística descritiva (média, desvio-padrão, mediana, mínimo e máximo);
  - Comparação entre os grupos (Sem IA vs. Com IA) pelo teste não paramétrico de **Mann-Whitney ($U$)**;
  - Tamanho do efeito (**$d$ de Cohen**);
  - **Correlação de Spearman ($\rho$)** entre autoavaliação, nota prévia (AP1) e desempenho real;
  - Mapeamento dos quadrantes de conhecimento frágil e comparação descritiva entre padrões de uso da IA;
  - Cálculo de poder estatístico.

---

## Como executar

1. Instale as dependências em Python 3:
   ```bash
   pip install openpyxl scipy numpy
   ```

2. Execute o script informando as planilhas de entrada do estudo:
   ```bash
   python analises_estatisticas.py \
     --recorrecao "Notas_Recorrecao_Estudo.xlsx" \
     --etapa1 "Respostas — Exercício Patinete (Etapa 1).xlsx" \
     --saida relatorio_estatistico.md
   ```
   *(O parâmetro `--saida` é opcional; sem ele, o relatório é impresso diretamente no terminal.)*

---

## Privacidade e anonimato dos participantes

As planilhas brutas (`.xlsx`) utilizadas como entrada **não são disponibilizadas neste repositório público** para preservar o sigilo e o anonimato dos estudantes voluntários, conforme o termo de consentimento aplicado na coleta de dados. No script, todos os registros de referência são tratados exclusivamente por códigos anonimizados (`A01`–`A12` e `B01`–`B12`), mantendo-se a exclusão do participante que não autorizou o uso de seus dados (`B07`).

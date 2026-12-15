# Airbnb em 10 cidades — trabalho de AI Data Modeling

Trabalho de grupo da unidade curricular **AI Data Modeling** (Pós-Graduação em Applied AI & Machine Learning,
2026/27, Prof. Jorge Caiado): análise exploratória de 279 712 anúncios e 5,4 milhões de avaliações da Airbnb em
10 cidades (Paris, Nova Iorque, Sydney, Roma, Rio de Janeiro, Istambul, Cidade do México, Banguecoque, Cidade do Cabo
e Hong Kong).

## O que está neste repositório

| Ficheiro / pasta | O que é |
|---|---|
| `Analise_Airbnb.ipynb` | **O notebook com toda a análise** (código Python comentado + explicações + gráficos) |
| `dados/` | Os dados (`Listings.csv` e `Reviews.csv`) comprimidos em ZIP |
| `graficos/` | Os 18 gráficos criados pelo notebook |
| `tabelas/resumo_cidades.csv` | Tabela-resumo por cidade criada pelo notebook |
| `entregaveis/Relatorio_Airbnb.pptx` (e `.pdf`) | O relatório em PowerPoint (15 diapositivos + encerramento + 4 anexos), com notas para o orador |
| `entregaveis/Sumario_Executivo_Airbnb.docx` (e `.pdf`) | O sumário executivo (2 páginas) |
| `scripts_entregaveis/` | Scripts Python que geram o PowerPoint e o sumário — **não é preciso mexer** |
| `requirements.txt` | Bibliotecas necessárias |

O código (nomes de variáveis e comentários) está em inglês; os textos, gráficos e tabelas estão em português.

## Como correr a análise

1. **Dados**: os ficheiros CSV são grandes demais para o GitHub (mais de 100 MB), por isso estão em ZIP na pasta
   `dados/`. Descompactar `dados/Listings.zip` e `dados/Reviews.zip` para a **pasta principal** (a mesma do notebook),
   ficando `Listings.csv` e `Reviews.csv` ao lado de `Analise_Airbnb.ipynb`.
2. **Bibliotecas**: `pip install -r requirements.txt` (ou usar o Anaconda, que já as traz quase todas).
3. **Notebook**:
   * no VS Code — abrir `Analise_Airbnb.ipynb`, escolher o kernel Python (canto superior direito) e carregar em
     **Run All**;
   * com o Anaconda — no *Anaconda Prompt*, nesta pasta, escrever `jupyter notebook Analise_Airbnb.ipynb`.

   Demora cerca de 30 segundos.

## Antes de entregar

Substituir `Grupo [n.º]` e `[nomes dos elementos do grupo]`:

* no notebook (primeira célula);
* no PowerPoint (diapositivos 1 e 16) e a `[data da apresentação]` no diapositivo 1;
* no sumário executivo (Word, topo da primeira página) — depois guardar de novo como PDF.

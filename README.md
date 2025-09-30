
# 📊 Automação de relatório Excel Binárias com Jupyter Notebook

## 📌 Descrição

Este projeto tem como objetivo automatizar o tratamento de planilhas Excel no formato binário (.xlsb), aplicando fórmulas personalizadas, processando dados e salvando os resultados em um novo arquivo.
O script lê arquivos binários, aplica regras de negócio pré-definidas (como verificações em colunas, cálculos e inserção de fórmulas) e gera uma saída pronta para análise.


## 🚀Funcionalidades

- Leitura de arquivos Excel em formato .xlsb.
- Aplicação de fórmulas e condições diretamente nas células.
- Detectar valores específicos em colunas (ex.: "NF CANCELADA", "NF INUTILIZADA").
- Escrita e salvamento automático do resultado final.


## 🛠️ Tecnologias Utilizadas

Python 3.x

Jupyter Notebook
## ⚙️ Como Executar

1. Clone este repositório:

```
git clone https://github.com/LucasMachado67/projeto-automacao-relatorio1630.git
    cd projeto-automacao-relatorio1630

```
2. Instale as dependências:
```
pip install -r requirements.txt
```
3. Executar o script:
```
python main.py
```
5. Os arquivos processados serão salvos na pasta output/.

> ⚠️ **Aviso:** Lembre-se de atualizar os valores das variaveis que contem o caminho das pastas input e output

## Estrutura do Projeto
![Estrutura](./imgs/estrutura.png)

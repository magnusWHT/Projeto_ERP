# Projeto ERP - Módulo Pedidos

Aplicação web simples para cadastrar e acompanhar pedidos de produção. O backend é desenvolvido com Flask e a interface é servida na mesma aplicação; os pedidos são persistidos em uma planilha Excel.

## Funcionalidades

- Cadastro de pedidos com número, cliente, peça, quantidade e prazo.
- Validação dos dados no backend.
- Listagem dos pedidos.
- Atualização da situação: `aberto`, `em produção` ou `entregue`.
- Contagem de pedidos por situação na interface.
- Persistência em `pedidos.xlsx`.
- Mensagem clara quando a planilha estiver aberta no Excel.

## Tecnologias

- Python 3
- Flask
- openpyxl
- HTML, CSS e JavaScript
- pytest

## Estrutura

```text
Projeto_ERP/
├── app.py           # Backend Flask e API de pedidos
├── pagina/
│   └── index.html   # Interface web
├── pedidos.xlsx     # Planilha com os pedidos
├── test_app.py      # Testes automatizados
├── ola_flask.py     # Exemplo inicial de Flask
├── lote_api.csv     # Dados de exemplo para testes por API
├── lote_robo.csv    # Dados de exemplo para automação
└── LEIAME.md        # Documento original do projeto
```

## Pré-requisitos

- Python 3.12 ou mais novo
- pip

## Instalação

Clone o repositório e instale as dependências:

```bash
git clone https://github.com/magnusWHT/Projeto_ERP.git
cd Projeto_ERP
python -m pip install flask openpyxl requests pytest
```

## Como executar

Inicie o servidor:

```bash
python app.py
```

Depois, acesse http://127.0.0.1:5000.

A aplicação cria `pedidos.xlsx` automaticamente na primeira execução, caso a planilha ainda não exista.

## API

| Método | Rota | Descrição |
| --- | --- | --- |
| `GET` | `/api/pedidos` | Lista todos os pedidos. |
| `POST` | `/api/pedidos` | Cadastra um pedido. |
| `PATCH` | `/api/pedidos/<numero>` | Atualiza a situação de um pedido. |

Exemplo de corpo para cadastro:

```json
{
  "numero": "OP-9001",
  "cliente": "Cliente Teste",
  "peca": "Eixo 25 mm",
  "quantidade": 10,
  "prazo": "2026-12-20"
}
```

Exemplo de atualização de situação:

```json
{
  "situacao": "em produção"
}
```

As situações válidas são `aberto`, `em produção` e `entregue`.

## Testes

Execute a suíte de testes com:

```bash
python -m pytest -v
```

Os testes usam uma planilha temporária e não alteram `pedidos.xlsx` da aplicação.

## Exemplo inicial

Para executar o aquecimento mínimo com Flask:

```bash
python ola_flask.py
```

As rotas disponíveis são `/`, `/api/hora` e `/api/dobro/<numero>`.

## Observações

- Não edite `pedidos.xlsx` enquanto uma operação estiver sendo realizada pelo backend.
- Feche a planilha no Excel antes de cadastrar ou atualizar pedidos.
- Para reiniciar os dados, pare o servidor e exclua `pedidos.xlsx`. A planilha será recriada na próxima execução.

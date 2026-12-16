"""ERP da Faísca: o backend do módulo Pedidos.

Rode com:   python app.py
Depois abra http://127.0.0.1:5000 no navegador. A página mostra o que ainda falta fazer.
Os dados ficam em pedidos.xlsx, nesta pasta. Só o backend mexe na planilha.
Para medir o progresso:   python -m pytest -v
"""
from datetime import date, datetime
from pathlib import Path

from flask import Flask, request
from openpyxl import Workbook, load_workbook

PASTA = Path(__file__).resolve().parent
PLANILHA = PASTA / "pedidos.xlsx"
COLUNAS = ["numero", "cliente", "peca", "quantidade", "prazo", "situacao", "criado_em"]
OBRIGATORIOS = ["numero", "cliente", "peca", "quantidade", "prazo"]
SITUACOES = ["aberto", "em produção", "entregue"]

# A pasta "pagina" guarda o HTML; o Flask entrega a página e a API no mesmo endereço
app = Flask(__name__, static_folder="pagina", static_url_path="")
app.json.ensure_ascii = False          # acentos aparecem normais no JSON: "produção", e não códigos ç


# ---------------------------------------------------------------- planilha
def garantir_planilha():
    """Cria a planilha só com o cabeçalho, se ela ainda não existir. (Pronta.)"""
    if not PLANILHA.exists():
        livro = Workbook()
        aba = livro.active
        aba.title = "Pedidos"
        aba.append(COLUNAS)
        livro.save(PLANILHA)


def como_texto(valor):
    """Datas digitadas no Excel voltam como datetime; a API devolve sempre AAAA-MM-DD. (Pronta.)"""
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    return valor


def ler_pedidos():
    """Devolve a lista de pedidos da planilha; cada pedido é um dicionário."""
    garantir_planilha()
    # TODO (terça) 1. Abra a planilha com load_workbook(PLANILHA) e pegue a aba ativa (.active)
    aba_pedidos = load_workbook(PLANILHA).active

    # TODO (terça) 2. Percorra as linhas a partir da 2ª: aba.iter_rows(min_row=2, values_only=True)
    pedidos = []
    for linha in aba_pedidos.iter_rows(min_row=2, values_only=True):
        if linha[0] is None:  # pula linhas vazias
            continue
        ## [pedido, cliente..... ] > 007, joaozinho -> {"pedido": "007", "cliente": "joaozinho", ...}
        pedido = dict(zip(COLUNAS, linha))

        # converte "AAAA-MM-DD"
        pedido['prazo'] = como_texto(pedido['prazo'])

        pedidos.append(pedido)
    return pedidos
         
    # TODO (terça) 3. Pule linhas vazias (primeira célula None)
    
    # TODO (terça) 4. Monte um dicionário por linha juntando COLUNAS e valores (dica: zip), usando como_texto()
    return []


def gravar_pedido(pedido):
    """Acrescenta um pedido no fim da planilha."""
    # TODO (terça) Abra a planilha, acrescente uma linha com os valores na ordem de COLUNAS (aba.append) e salve
    garantir_planilha()

    #1. Abre a planilha
    planilha = load_workbook(PLANILHA)

    #2. Adicionar os valores na ordem das colunas do cabecalho
    valores = [pedido[coluna] for coluna in COLUNAS] 

    #3. Acrescentar no fim da linha
    planilha.active.append(valores)

    #4. Salvar a planilha
    planilha.save(PLANILHA)


def atualizar_situacao(numero, situacao):
    """Muda a situação do pedido e devolve o pedido atualizado, ou None se não existir."""
    garantir_planilha()
    livro = load_workbook(PLANILHA)
    aba = livro.active
    coluna_numero = COLUNAS.index("numero")
    coluna_situacao = COLUNAS.index("situacao")
    numero_buscado = str(numero).strip()

    for linha in aba.iter_rows(min_row=2):
        valor_numero = linha[coluna_numero].value
        if valor_numero is None or str(valor_numero).strip() != numero_buscado:
            continue

        linha[coluna_situacao].value = situacao
        livro.save(PLANILHA)
        pedido = dict(zip(COLUNAS, (celula.value for celula in linha)))
        pedido["prazo"] = como_texto(pedido["prazo"])
        livro.close()
        return pedido

    livro.close()
    return None


# ---------------------------------------------------------------- regras
def validar(dados, pedidos):
    """Devolve a mensagem de erro, ou None quando o pedido está certo."""
    for campo in OBRIGATORIOS:
        valor = dados.get(campo)
        if valor is None or not str(valor).strip():
            return f"O campo '{campo}' é obrigatório."

    try:
        quantidade = dados["quantidade"]
        if isinstance(quantidade, bool):
            raise ValueError
        quantidade_inteira = int(quantidade)
        if isinstance(quantidade, float) and not quantidade.is_integer():
            raise ValueError
    except (TypeError, ValueError):
        return "A quantidade deve ser um número inteiro maior que zero."
    if quantidade_inteira < 1:
        return "A quantidade deve ser um número inteiro maior que zero."

    prazo = str(dados["prazo"]).strip()
    try:
        if date.fromisoformat(prazo).isoformat() != prazo:
            raise ValueError
    except ValueError:
        return "O prazo deve estar no formato AAAA-MM-DD."

    numero = str(dados["numero"]).strip()
    if any(str(pedido["numero"]).strip() == numero for pedido in pedidos):
        return f"Já existe um pedido com o número {numero}."

    return None


# ---------------------------------------------------------------- rotas
@app.get("/")
def pagina():
    return app.send_static_file("index.html")             # (Pronta.)


@app.get("/api/pedidos")
def listar():
    # TODO (terça) Devolva a lista de ler_pedidos(): o Flask transforma a lista em JSON sozinho
    return ler_pedidos()


@app.post("/api/pedidos")
def cadastrar():
    dados = request.get_json(silent=True) or {}            # o que a página mandou, como dicionário
    # TODO (terça) 1. erro = validar(dados, ler_pedidos()); se houver erro, devolva {"erro": erro}, 400
    erro = validar(dados, ler_pedidos())
    if erro: 
        return {"erro": erro}, 400
    # TODO (terça) 2. Monte o pedido: os campos de OBRIGATORIOS (quantidade como int), situacao "aberto"
    #                 e criado_em com datetime.now().strftime("%Y-%m-%d %H:%M")
    pedido = {
        "numero": str(dados["numero"]).strip(),
        "cliente": str(dados["cliente"]).strip(),
        "peca": str(dados["peca"]).strip(),
        "quantidade": int(dados["quantidade"]),
        "prazo": str(dados["prazo"]),
        "situacao": "aberto",
        "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M")
    }

    gravar_pedido(pedido=pedido)
    # TODO (terça) 3. gravar_pedido(pedido) e devolva pedido, 201   (201 = criado)
    return pedido, 201


@app.patch("/api/pedidos/<numero>")
def mudar_situacao(numero):
    dados = request.get_json(silent=True) or {}
    # TODO (quarta) Situação fora de SITUACOES: 400 com mensagem
    if "situacao" not in dados or dados["situacao"] not in SITUACOES:
        return {"erro": f"Situação inválida. Deve ser uma das: {', '.join(SITUACOES)}"}, 400
    # TODO (quarta) pedido = atualizar_situacao(numero, ...); se for None: 404; se não, devolva o pedido
    pedido = atualizar_situacao(numero, dados["situacao"])
    if pedido is None:
        return {"erro": "Pedido não encontrado."}, 404
    return pedido


# TODO (quarta) Planilha aberta no Excel: tire o # das 3 linhas abaixo e escreva a mensagem para o usuário
@app.errorhandler(PermissionError)
def planilha_aberta(erro):
    return {"erro": "A planilha está aberta no Excel. Feche-a e tente novamente."}, 503


if __name__ == "__main__":
    garantir_planilha()
    # threaded=False: um pedido por vez, então dois robôs nunca gravam na planilha ao mesmo tempo
    app.run(debug=True, threaded=False)

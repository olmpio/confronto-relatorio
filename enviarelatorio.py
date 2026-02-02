import os
import pandas as pd
import smtplib
from pathlib import Path
from email.message import EmailMessage
from datetime import datetime



# Abastecer Planilhas de vendas e dos pedidos
ARQ_PEDIDOS = Path("entrada/pedidos.xlsx")
ARQ_VENDAS  = Path("entrada/vendas.xlsx")

# Nomes das colunas 
COL_PEDIDO = "ID_DO_PEDIDO"     # arquivo 1
COL_ID     = "Identificação"    # arquivo 2
COL_COO    = "COO Venda"        # arquivo 2  ✅ corrigido

# Configuração do E-mail 
SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 465

EMAIL_REMETENTE = os.getenv("RELATORIO_EMAIL", "matomateira@gmail.com")
EMAIL_SENHA_APP = os.getenv("RELATORIO_SENHA_APP", "bdjn hjiv bsba luwx")
EMAIL_DESTINO   = os.getenv("RELATORIO_DESTINO", "pedrolimpio99@gmail.com")

ASSUNTO = "Relatório COO - Cruzamento de Pedidos"

PASTA_SAIDA = Path("saida")
PASTA_SAIDA.mkdir(exist_ok=True)

def ler_arquivo(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {path.resolve()}")

    suf = path.suffix.lower()
    if suf == ".csv":
        return pd.read_csv(path, dtype=str, sep=None, engine="python")
    if suf in (".xlsx", ".xls"):
        return pd.read_excel(path, dtype=str)
    raise ValueError(f"Formato não suportado: {suf} (use .xlsx/.xls/.csv)")

def norm(s: pd.Series) -> pd.Series:
    return s.fillna("").astype(str).str.strip()

def enviar_email_com_anexo(anexo: Path, corpo: str) -> None:
    msg = EmailMessage()
    msg["From"] = EMAIL_REMETENTE
    msg["To"] = EMAIL_DESTINO
    msg["Subject"] = ASSUNTO
    msg.set_content(corpo)

    with open(anexo, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=anexo.name
        )

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.login(EMAIL_REMETENTE, EMAIL_SENHA_APP)
        smtp.send_message(msg)

##PRINCIPAL##

def main():
    # Analise do Arquivos adicionados(Pedidos e Vendas)
    df_pedidos = ler_arquivo(ARQ_PEDIDOS)
    df_vendas  = ler_arquivo(ARQ_VENDAS)

    # Checkar as colunas
    if COL_PEDIDO not in df_pedidos.columns:
        raise KeyError(
            f"Coluna '{COL_PEDIDO}' não encontrada em {ARQ_PEDIDOS.name}. "
            f"Colunas disponíveis: {list(df_pedidos.columns)}"
        )

    for col in [COL_ID, COL_COO]:
        if col not in df_vendas.columns:
            raise KeyError(
                f"Coluna '{col}' não encontrada em {ARQ_VENDAS.name}. "
                f"Colunas disponíveis: {list(df_vendas.columns)}"
            )

    #  Normalizar chaves
    df_pedidos[COL_PEDIDO] = norm(df_pedidos[COL_PEDIDO])
    df_vendas[COL_ID]      = norm(df_vendas[COL_ID])
    df_vendas[COL_COO]     = norm(df_vendas[COL_COO])

    #  Resolver duplicados na Identificação (pega o ÚLTIMO COO por Identificação)
    df_vendas_unique = df_vendas.drop_duplicates(subset=[COL_ID], keep="last")

    #  Cruzar (left join para manter todos os pedidos)
    df_final = df_pedidos.merge(
        df_vendas_unique[[COL_ID, COL_COO]],
        left_on=COL_PEDIDO,
        right_on=COL_ID,
        how="left"
    )

    #  Ajustar saída
    df_final.drop(columns=[COL_ID], inplace=True, errors="ignore")
    df_final.rename(columns={COL_COO: "COO_VENDA"}, inplace=True)

    df_final["STATUS"] = df_final["COO_VENDA"].apply(
        lambda x: "OK" if str(x).strip() != "" else "NÃO ENCONTRADO"
    )

    total = len(df_final)
    ok = int((df_final["STATUS"] == "OK").sum())
    nao = total - ok

    #  Salvar relatório
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    saida = PASTA_SAIDA / f"relatorio_coo_{timestamp}.xlsx"
    df_final.to_excel(saida, index=False)

    #  Montar corpo e enviar
    corpo = (
        "Olá!\n\n"
        "Segue relatório do dia anterior do cruzamento de COO como solicitado.\n\n"
        f"Arquivo de pedidos: {ARQ_PEDIDOS.name}\n"
        f"Arquivo de vendas: {ARQ_VENDAS.name}\n\n"
        f"Total de pedidos: {total}\n"
        f"Com COO encontrado: {ok}\n"
        f"Sem COO: {nao}\n\n"
        f"Relatório em anexo: {saida.name}\n"
        "Ass. Pedro"
    )

    enviar_email_com_anexo(saida, corpo)
    print(f"OK: Relatório gerado e e-mail enviado. Arquivo: {saida.resolve()}")

if __name__ == "__main__":
    main()

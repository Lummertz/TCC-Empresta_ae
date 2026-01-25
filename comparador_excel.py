"""
Ferramenta para comparar colunas entre abas de um arquivo Excel.

O código foi reestruturado para evitar que linhas válidas sejam
marcadas como erro por normalizações inconsistentes e para melhorar
performance ao pré-normalizar os dados.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date
from typing import Iterable, List, Sequence, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from tkinter import Tk, StringVar, BooleanVar, Label, Button, Entry, Checkbutton, filedialog, messagebox, ttk

ROXO = PatternFill(start_color="800080", end_color="800080", fill_type="solid")
VERMELHO = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")


# ================= NORMALIZAÇÕES =================

def normalizar_texto(valor: object, *, remover_letras: bool = False) -> str:
    if pd.isna(valor):
        return ""

    if isinstance(valor, (int, float)):
        texto = (
            str(int(round(valor)))
            if abs(valor - round(valor)) < 1e-9
            else str(valor)
        )
    else:
        texto = str(valor)

    texto = texto.strip().lower()
    texto = re.sub(r"\s+", " ", texto)

    if remover_letras:
        # Mantém apenas dígitos, barras, pontos e hífens (remove letras e símbolos como & $ ! # etc.)
        texto = re.sub(r"[^0-9/.-]", "", texto)
    else:
        # Mantém letras/números e caracteres de data/pontuação, removendo símbolos extras (& $ ! # etc.)
        texto = re.sub(r"[^0-9a-z/.-]", "", texto)
    return texto


def normalizar_valor(valor: object) -> float | None:
    if pd.isna(valor):
        return None

    texto = (
        str(valor)
        .strip()
        .lower()
        .replace("r$", "")
        .replace(".", "")
        .replace(",", ".")
    )

    try:
        return round(float(texto), 2)
    except Exception:
        return None


def normalizar_data(valor: object) -> date | None:
    if pd.isna(valor):
        return None

    if str(valor).strip() in {"0", "0.0"}:
        return None

    if isinstance(valor, (int, float)):
        if valor == 0:
            return None
        try:
            return (pd.to_datetime("1899-12-30") + pd.to_timedelta(valor, unit="D")).date()
        except Exception:
            return None

    try:
        return pd.to_datetime(valor, dayfirst=True).date()
    except Exception:
        return None


@dataclass(frozen=True)
class LinhaNormalizada:
    texto: str
    data: date | None
    valor: float | None

    @classmethod
    def from_row(cls, linha: pd.Series, colunas: Sequence[str], *, remover_letras: bool = False) -> "LinhaNormalizada":
        return cls(
            texto=normalizar_texto(linha[colunas[0]], remover_letras=remover_letras),
            data=normalizar_data(linha[colunas[1]]),
            valor=normalizar_valor(linha[colunas[2]]),
        )

    def comparar(self, outra: "LinhaNormalizada") -> Tuple[int, List[bool]]:
        iguais: List[bool] = []

        iguais.append(self.texto == outra.texto)
        iguais.append(self.data == outra.data)

        if self.valor is None or outra.valor is None:
            iguais.append(False)
        else:
            iguais.append(abs(self.valor - outra.valor) < 0.01)

        total = sum(iguais)
        return total, iguais


# ================= PROCESSAMENTO =================

def processar_planilha(caminho: str, aba_base: str, col_base: Sequence[str], col_cmp: Sequence[str], *, remover_letras: bool = False):
    xls = pd.ExcelFile(caminho)

    df_base = pd.read_excel(xls, aba_base)
    base_normalizada = [
        LinhaNormalizada.from_row(linha, col_base, remover_letras=remover_letras)
        for _, linha in df_base.iterrows()
    ]

    aprovados: List[Tuple[pd.Series, bool]] = []
    erros: List[Tuple[pd.Series, List[bool]]] = []
    duplicados: set[LinhaNormalizada] = set()

    for aba in xls.sheet_names:
        if aba in {aba_base, "APROVADOS", "ERROS"}:
            continue

        df_cmp = pd.read_excel(xls, aba)

        for _, linha_cmp in df_cmp.iterrows():
            ln_cmp = LinhaNormalizada.from_row(linha_cmp, col_cmp, remover_letras=remover_letras)

            melhor_score = (-1, -1, -1, -1)  # (total, texto, data, valor)
            melhor_diff: List[bool] | None = None
            achou = False

            for ln_base in base_normalizada:
                total, iguais = ln_cmp.comparar(ln_base)
                score = (total, int(iguais[0]), int(iguais[1]), int(iguais[2]))

                if total == 3:
                    duplicado = ln_cmp in duplicados
                    duplicados.add(ln_cmp)

                    linha_saida = preparar_saida(linha_cmp, col_cmp)
                    aprovados.append((linha_saida, duplicado))
                    achou = True
                    break

                if score > melhor_score:
                    melhor_score = score
                    melhor_diff = iguais

            if not achou and melhor_score[0] > 0 and melhor_diff is not None:
                erros.append((preparar_saida(linha_cmp, col_cmp), melhor_diff))

    escrever_resultado(caminho, aprovados, erros, col_cmp)

    return aprovados, erros


# ================= FORMATAÇÃO/SAÍDA =================

def preparar_saida(linha: pd.Series, col_cmp: Sequence[str]) -> pd.Series:
    linha = linha.copy()

    if col_cmp[1] in linha:
        data = normalizar_data(linha[col_cmp[1]])
        if data:
            linha[col_cmp[1]] = data

    if col_cmp[2] in linha:
        valor = normalizar_valor(linha[col_cmp[2]])
        if valor is not None:
            linha[col_cmp[2]] = valor

    return linha


def normalizar_datas_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    colunas_data = [c for c in df.columns if re.search(r"data|vencimento", str(c), re.IGNORECASE)]

    for col in colunas_data:
        df[col] = df[col].where(~df[col].isin([0, "0", "0.0"]), None)

        def _coerce(val):
            if pd.isna(val):
                return None
            if isinstance(val, (int, float)) and val != 0:
                try:
                    return (pd.to_datetime("1899-12-30") + pd.to_timedelta(val, unit="D")).date()
                except Exception:
                    return None
            try:
                return pd.to_datetime(val, dayfirst=True).date()
            except Exception:
                return None

        df[col] = df[col].apply(_coerce)
        df[col] = df[col].where(df[col].notna(), None)

    return df


def formatar_datas_e_percentual(ws):
    headers = [c.value for c in ws[1]]
    colunas_data = [idx for idx, header in enumerate(headers, start=1) if re.search(r"data|vencimento", str(header), re.IGNORECASE)]
    for idx in colunas_data:
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=idx).number_format = "DD/MM/YYYY"


def escrever_resultado(caminho: str, aprovados: Iterable[Tuple[pd.Series, bool]], erros: Iterable[Tuple[pd.Series, List[bool]]], col_cmp: Sequence[str]):
    aprovados = list(aprovados)
    erros = list(erros)

    with pd.ExcelWriter(caminho, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
        if aprovados:
            df_aprovados = normalizar_datas_dataframe(pd.DataFrame([a[0] for a in aprovados]))
            df_aprovados.to_excel(w, "APROVADOS", index=False)
        if erros:
            df_erros = normalizar_datas_dataframe(pd.DataFrame([e[0] for e in erros]))
            df_erros.to_excel(w, "ERROS", index=False)

    wb = load_workbook(caminho)

    if "APROVADOS" in wb:
        ws = wb["APROVADOS"]
        for i, (_, duplicado) in enumerate(aprovados, start=2):
            if duplicado:
                for c in ws[i]:
                    c.fill = ROXO
        formatar_datas_e_percentual(ws)

    if "ERROS" in wb:
        ws = wb["ERROS"]
        headers = [c.value for c in ws[1]]

        for i, (_, diff) in enumerate(erros, start=2):
            for j, ok in enumerate(diff):
                if not ok and col_cmp[j] in headers:
                    col_idx = headers.index(col_cmp[j]) + 1
                    ws.cell(row=i, column=col_idx).fill = VERMELHO

        formatar_datas_e_percentual(ws)

    wb.save(caminho)


# ================= UI =================

def processar():
    if not arquivo.get():
        messagebox.showerror("Erro", "Selecione um arquivo Excel")
        return

    caminho = arquivo.get()
    col_base = [c.strip() for c in col_base_txt.get().split(",")]
    col_cmp = [c.strip() for c in col_cmp_txt.get().split(",")]
    aba_base = aba_base_cb.get()

    if len(col_base) != 3 or len(col_cmp) != 3:
        messagebox.showerror("Erro", "Informe exatamente 3 colunas em cada lado")
        return

    try:
        aprovados, erros = processar_planilha(
            caminho,
            aba_base,
            col_base,
            col_cmp,
            remover_letras=ign_letras.get(),
        )
    except KeyError as exc:
        messagebox.showerror("Erro", f"Coluna não encontrada: {exc}")
        return
    except FileNotFoundError:
        messagebox.showerror("Erro", "Arquivo não encontrado")
        return
    except Exception as exc:  # pylint: disable=broad-except
        messagebox.showerror("Erro inesperado", str(exc))
        return

    if not aprovados and not erros:
        messagebox.showinfo(
            "Resultado",
            "Infelizmente não obtivemos nenhum dado coincidente com as informações solicitadas.",
        )
    else:
        messagebox.showinfo("Sucesso", "Processamento concluído corretamente.")


def escolher_arquivo():
    arq = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if arq:
        arquivo.set(arq)
        xls = pd.ExcelFile(arq)
        aba_base_cb["values"] = xls.sheet_names


root = Tk()
root.title("Comparador de Planilhas")
root.geometry("780x460")

arquivo = StringVar()
ign_letras = BooleanVar(value=True)

Label(root, text="Arquivo Excel").pack()
Button(root, text="Selecionar", command=escolher_arquivo).pack()

Label(root, text="Aba base").pack()
aba_base_cb = ttk.Combobox(root)
aba_base_cb.pack()

Label(root, text="Colunas BASE (Nº Doc, Data Vencimento, Valor (R$))").pack()
col_base_txt = Entry(root, width=80)
col_base_txt.pack()

Label(root, text="Colunas COMPARAÇÃO (Contrato, Vencimento, Total do boleto)").pack()
col_cmp_txt = Entry(root, width=80)
col_cmp_txt.pack()

Checkbutton(root, text="Ignorar letras (A–Z)", variable=ign_letras).pack()

Button(root, text="PROCESSAR", height=2, command=processar).pack(pady=20)

if __name__ == "__main__":
    root.mainloop()

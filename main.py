from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import StreamingResponse, FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
import pdfplumber
import re
from datetime import datetime
import pandas as pd
from io import BytesIO
import os

from pydantic import BaseModel
from typing import List

app = FastAPI()

# Modelo para adicionar milionário
class Milionario(BaseModel):
    nome: str

MILIONARIOS = []

# Montar arquivos estáticos
if not os.path.exists("static"):
    os.makedirs("static")

app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/milionarios", response_model=List[str])
async def listar_milionarios():
    return MILIONARIOS

@app.post("/milionarios")
async def adicionar_milionario(milionario: Milionario):
    if milionario.nome not in MILIONARIOS:
        MILIONARIOS.append(milionario.nome)
        return {"mensagem": f"{milionario.nome} adicionado com sucesso."}
    return {"mensagem": "Nome já existe na lista."}

@app.delete("/milionarios/{nome}")
async def remover_milionario(nome: str):
    if nome in MILIONARIOS:
        MILIONARIOS.remove(nome)
        return {"mensagem": f"{nome} removido com sucesso."}
    raise HTTPException(status_code=404, detail="Nome não encontrado na lista.")

@app.get("/", response_class=HTMLResponse)
async def read_root():
    index_path = os.path.join("static", "index.html")
    if os.path.exists(index_path):
        with open(index_path, "r", encoding="utf-8") as f:
            return HTMLResponse(content=f.read())
    return HTMLResponse(content="<h1>Frontend não encontrado na pasta /static</h1>")

def extrair_dados_pdf_segmentado(pdf_bytes):
    dados = []
    categoria_atual = None
    padrao_vcto = re.compile(r"VCTO\s+(\d{2}/\d{2}/\d{4})\s+(.*?)\s+(\d{1,3}(?:\.\d{3})*,\d{2})")

    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if not texto:
                continue
            linhas = texto.split('\n')
            for linha in linhas:
                # Detecta título de seção
                linha_upper = linha.upper()
                if 'FUNDO DE RESERVA' in linha_upper:
                    categoria_atual = 'Fundo de Reserva'
                    continue
                elif 'MULTA/CORRECAO' in linha_upper:
                    categoria_atual = 'Multa/Correção'
                    continue
                elif 'DRAGAGEM' in linha_upper:
                    categoria_atual = 'Dragagem'
                    continue
                elif 'COBRANÇA JURÍDICA' in linha_upper or 'JURÍDICO' in linha_upper:
                    categoria_atual = 'Cobrança Jurídica'
                    continue
                elif 'ACORDO' in linha_upper:
                    categoria_atual = 'Acordo'
                    continue
                elif 'ADIMPLENTE' in linha_upper:
                    categoria_atual = 'Adimplente'
                    continue

                match = padrao_vcto.search(linha)
                if match:
                    data_str, descricao, valor_str = match.groups()
                    try:
                        data_vcto = datetime.strptime(data_str, "%d/%m/%Y")
                        valor = float(valor_str.replace('.', '').replace(',', '.'))
                        dados.append({
                            'vcto': data_vcto.strftime("%Y-%m-%d"),
                            'descricao': descricao.strip(),
                            'valor': valor,
                            'categoria': categoria_atual or 'Sem Categoria'
                        })
                    except Exception:
                        continue
    df = pd.DataFrame(dados)
    return df

def faixa_atraso(meses):
    if meses <= 0:
        return "Adimplente"
    elif meses <= 1:
        return "30 dias"
    elif meses <= 2:
        return "60 dias"
    elif meses <= 3:
        return "90 dias"
    else:
        return ">90 dias"

@app.post("/analisar")
async def analisar_pdf(file: UploadFile = File(...)):
    if not file.filename.lower().endswith('.pdf'):
        raise HTTPException(status_code=400, detail="Envie um arquivo PDF.")

    content = await file.read()
    df = extrair_dados_pdf_segmentado(content)
    if df.empty:
        raise HTTPException(status_code=400, detail="Nenhum dado extraído do PDF.")

    # Calcular meses de atraso
    hoje = datetime.now()
    df['vcto_date'] = pd.to_datetime(df['vcto'])
    df['meses_atraso'] = df['vcto_date'].apply(lambda d: (hoje.year - d.year) * 12 + (hoje.month - d.month))
    df['faixa_atraso'] = df['meses_atraso'].apply(faixa_atraso)

    # Marcar milionários (exemplo: verificar se descrição contém nome milionário)
    df['milionario'] = df['descricao'].apply(lambda x: any(nome.lower() in x.lower() for nome in MILIONARIOS))

    # Separar abas
    df_devedores = df[df['faixa_atraso'].isin(['30 dias', '60 dias', '90 dias'])]
    df_juridico = df[df['faixa_atraso'] == '>90 dias']
    df_milionarios = df[df['milionario']]
    df_acordos = df[df['categoria'].str.lower() == 'acordo']
    df_adimplentes = df[df['faixa_atraso'] == 'Adimplente']

    resumo = {
        'total_itens': len(df),
        'valor_total': df['valor'].sum(),
        'total_criticos_>90': len(df_juridico),
        'valor_criticos_>90': df_juridico['valor'].sum(),
        'total_acordos': len(df_acordos),
        'valor_acordos': df_acordos['valor'].sum(),
        'total_adimplentes': len(df_adimplentes),
        'valor_adimplentes': df_adimplentes['valor'].sum(),
    }
    df_resumo = pd.DataFrame([resumo])

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_devedores.to_excel(writer, sheet_name='Devedores 30-90 dias', index=False)
        df_juridico.to_excel(writer, sheet_name='Cobrança Jurídica', index=False)
        df_milionarios.to_excel(writer, sheet_name='Devedores Milionários', index=False)
        df_acordos.to_excel(writer, sheet_name='Devedores em Acordo', index=False)
        df_adimplentes.to_excel(writer, sheet_name='Adimplentes', index=False)
        df_resumo.to_excel(writer, sheet_name='Resumo Financeiro', index=False)

    output.seek(0)
    return StreamingResponse(output, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": f'attachment; filename="analise_condominio.xlsx"'})
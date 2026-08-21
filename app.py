import streamlit as st
import pandas as pd
import fitz # PyMuPDF
import re
import io
import zipfile
import os
from datetime import datetime


# 1. TEMA: criar arquivo de configuração mínimo para ajustar a cor primária
os.makedirs('.streamlit', exist_ok=True)
with open('.streamlit/config.toml', 'w', encoding='utf-8') as f:
  f.write('[theme]\n')
  f.write('base="light"\n')
  f.write('primaryColor="#12D0FF"\n')


# CONFIGURAÇÃO DA PÁGINA

st.set_page_config(page_title="Automação Sabesp", page_icon="📄", layout="wide")
st.title("Automação Financeira - Sabesp")
st.markdown("Extração e Mesclagem de Comprovantes e Guias")

# Forçar fundo suave e garantir a cor primária visualmente
# (visual: using .streamlit/config.toml theme)


# FUNÇÕES AUXILIARES

def limpar_nome(nome):
  return re.sub(r'[\/*?:"<>|]', "", str(nome)).strip()

def normalizar_para_nome_arquivo(texto):
  texto = limpar_nome(texto)
  texto = re.sub(r'\s+', '_', texto)
  texto = re.sub(r'_+', '_', texto)
  return texto.strip('_')

def extrair_numeros(texto):
  if pd.isna(texto) or str(texto).lower() == 'nan': return ""
  texto_str = str(texto).strip()
  if texto_str.endswith(".0"): texto_str = texto_str[:-2]
  return re.sub(r'\D', '', texto_str)


def load_input_dataframe(uploaded_file):
  uploaded_file.seek(0)
  filename = str(uploaded_file.name or "").lower()
  if filename.endswith('.csv'):
    try:
      return pd.read_csv(uploaded_file, sep=None, engine='python', encoding='utf-8', on_bad_lines='skip')
    except Exception:
      uploaded_file.seek(0)
      return pd.read_csv(uploaded_file, sep=';', engine='python', encoding='utf-8', on_bad_lines='skip')
  return pd.read_excel(uploaded_file)


def extrair_nome_municipio(razao_social):
  texto = str(razao_social or "").upper().strip()
  texto = re.sub(r'[\./,;:]+', ' ', texto)
  texto = re.sub(r'\s+', ' ', texto).strip()

  prefixes = [
    r'^PREFEITURA\s+MUNICIPAL\s+DE\s+',
    r'^PREFEITURA\s+MUNICIPAL\s+DO\s+',
    r'^PREFEITURA\s+MUNICIPAL\s+DA\s+',
    r'^PREF\.\s*MUNICIPAL\s+DE\s+',
    r'^PREF\.\s*MUNICIPAL\s+DO\s+',
    r'^PREF\.\s*MUNICIPAL\s+DA\s+',
    r'^PREF\s*MUNICIPAL\s+DE\s+',
    r'^PREF\s*MUNICIPAL\s+DO\s+',
    r'^PREF\s*MUNICIPAL\s+DA\s+',
    r'^PREF(?:\.|\s*)MUNICIPAL\s+DE\s+',
    r'^PREF(?:\.|\s*)MUNICIPAL\s+DO\s+',
    r'^PREF(?:\.|\s*)MUNICIPAL\s+DA\s+',
    r'^PREF(?:\.|\s*)MUNICIPAL(?:\.|\s*)DE\s+',
    r'^PREF(?:\.|\s*)MUNICIPAL(?:\.|\s*)DO\s+',
    r'^PREF(?:\.|\s*)MUNICIPAL(?:\.|\s*)DA\s+',
    r'^PREFEITURA\s+MUNICIPIO\s+DE\s+',
    r'^PREFEITURA\s+MUNICIPIO\s+DO\s+',
    r'^PREFEITURA\s+MUNICIPIO\s+DA\s+',
    r'^PREFEITURA\s+MUN\s*DE\s+',
    r'^PREFEITURA\s+MUN\s*DO\s+',
    r'^PREFEITURA\s+MUN\s*DA\s+',
    r'^PREFEITURA\s+DE\s+',
    r'^PREFEITURA\s+',
    r'^PREF\s*MUNIC\s*DE\s+',
    r'^PREF\s*MUNIC\s*DO\s+',
    r'^PREF\s*MUNIC\s*DA\s+',
    r'^PREF\s*MUNICIPIO\s+DE\s+',
    r'^PREF\s*MUNICIPIO\s+DO\s+',
    r'^PREF\s*MUNICIPIO\s+DA\s+',
    r'^PREF(?:\.|\s*)MUNIC(?:\.|\s*)DE\s+',
    r'^PREF(?:\.|\s*)MUNIC(?:\.|\s*)DO\s+',
    r'^PREF(?:\.|\s*)MUNIC(?:\.|\s*)DA\s+',
    r'^PREF(?:\.|\s*)MUN(?:\.|\s*)DE\s+',
    r'^PREF(?:\.|\s*)MUN(?:\.|\s*)DO\s+',
    r'^PREF(?:\.|\s*)MUN(?:\.|\s*)DA\s+',
    r'^PREF\s*DE\s+',
    r'^PREF\s*MUNIC\s*',
    r'^MUNICIPAL\s+DE\s+',
    r'^MUNICIPAL\s+DO\s+',
    r'^MUNICIPAL\s+DA\s+',
    r'^MUNICIPAL\s+',
    r'^MUNICIPIO\s+DE\s+',
    r'^MUNICIPIO\s+DO\s+',
    r'^MUNICIPIO\s+DA\s+',
    r'^MUNICIPIO\s+',
  ]

  for prefix in prefixes:
    texto = re.sub(prefix, '', texto)

  texto = re.sub(r'\s+', ' ', texto).strip()
  return texto or 'SEM_NOME'


def gerar_nome_comprovante(razao_social, mes):
  municipio = normalizar_para_nome_arquivo(extrair_nome_municipio(razao_social))
  ano_atual = datetime.now().year
  return f"{mes}_ISS_{municipio}_{ano_atual}_COMPROVANTE"


def formatar_valor_para_nome(valor_raw):
  """Formata o valor bruto para uma versão segura em nome de arquivo.
  Exemplos: 'R$ 1.234,56' -> '1234.56'
  """
  if valor_raw is None:
    return None
  s = str(valor_raw).strip()
  if s == '' or s.lower() == 'nan':
    return None
  # Remover simbolos de moeda e espaços
  s = re.sub(r'[R$€£\s]+', '', s)
  # Trocar separador de milhares e decimal
  # Primeiro remover pontos que representam milhares (ex: 1.234.567,89)
  # Se houver vírgula, assumimos formato pt-BR
  if ',' in s and s.count(',') == 1:
    s = s.replace('.', '')
    s = s.replace(',', '.')
  else:
    # remover possíveis separadores de milhares
    s = s.replace(',', '')
  # Manter apenas dígitos e ponto
  s = re.sub(r'[^0-9\.]', '', s)
  if s == '':
    return None
  try:
    v = float(s)
    return f"{v:.2f}"
  except Exception:
    # fallback: return cleaned string
    return s

def formatar_bb(p):
  if not p: return ""
  if len(p) == 48: return f"{p[0:11]}-{p[11:12]} {p[12:23]}-{p[23:24]} {p[24:35]}-{p[35:36]} {p[36:47]}-{p[47:48]}"
  elif len(p) == 47: return f"{p[0:5]}.{p[5:10]} {p[10:15]}.{p[15:21]} {p[21:26]}.{p[26:32]} {p[32:33]} {p[33:47]}"
  return p

def gerar_nome_unico(lista_nomes, nome_base):
  caminho = f"{nome_base}.pdf"
  contador = 1
  while caminho in lista_nomes:
    caminho = f"{nome_base} ({contador}).pdf"
    contador += 1
  lista_nomes.add(caminho)
  return caminho


# SISTEMA DE ABAS

tab1, tab2 = st.tabs(["📄 1. Extrair Comprovantes", "🔗 2. Juntar Guias e Comprovantes"])


# ABA 1 - EXTRAÇÃO

with tab1:
  st.subheader("Extração de Lotes (Itaú e BB)")
  
  excel_file = st.file_uploader("1. Planilha Excel ou CSV", type=["xlsx", "xls", "csv"], key="excel_ext")
  
  col1, col2 = st.columns(2)
  with col1:
    pdf_itau_files = st.file_uploader("2. PDFs Itaú (Opcional)", type=["pdf"], accept_multiple_files=True, key="itau_ext")
  with col2:
    pdf_bb_files = st.file_uploader("3. PDFs Banco do Brasil (Opcional)", type=["pdf"], accept_multiple_files=True, key="bb_ext")

  mes_informado = st.selectbox(
    "4. Mês dos comprovantes",
    options=[f"{mes:02d}" for mes in range(1, 13)],
    key="mes_comprovantes"
  )

  if st.button("INICIAR EXTRAÇÃO", use_container_width=True, type="primary"):
      if not excel_file:
        st.warning("⚠️ Faça o upload da planilha Excel para iniciar.")
      elif not pdf_itau_files and not pdf_bb_files:
        st.warning("⚠️ Faça o upload de pelo menos um arquivo PDF (Itaú ou BB).")
      else:
        with st.spinner("Lendo PDFs e varrendo dados... Isso pode levar um minuto."):
          log_msgs = []
          nao_encontrados = []
          relatorio_duplicados = []
          
          zip_buffer = io.BytesIO()
          arquivos_gerados_nomes = set()

          df = load_input_dataframe(excel_file)
          df.columns = df.columns.str.strip()

          alvos = []
          contagem_chaves = {}

          for index, row in df.iterrows():
            linha_excel = index + 2
            nome_bruto = str(row.get('NOME COMPROVANTE', ''))
            razao_social = str(row.get('Razão Social', '') or row.get('Razao Social', '')).strip()
            if not razao_social and nome_bruto.lower() == 'nan':
              continue

            cod_original = str(row.get('Código de Barras', '') or row.get('COD DE BARRAS', '')).strip()
            cod_num = extrair_numeros(cod_original)
            # Ler Valor Total (várias possíveis variações de nome de coluna)
            valor_raw = (row.get('Valor Total') if 'Valor Total' in row else
                         (row.get('VALOR TOTAL') if 'VALOR TOTAL' in row else
                         (row.get('Valor') if 'Valor' in row else
                         (row.get('VALOR') if 'VALOR' in row else None))))
            valor_formatado = formatar_valor_para_nome(valor_raw)
            
            comp_original = str(row.get('Nº FATURA', '')).strip()
            comp_num = extrair_numeros(comp_original)

            chave = cod_num if cod_num else comp_num
            if chave:
              contagem_chaves[chave] = contagem_chaves.get(chave, 0) + 1

            alvos.append({
              "linha_excel": linha_excel,
              "nome_original": limpar_nome(nome_bruto),
              "razao_social": razao_social,
              "valor_total": valor_formatado,
              "cod_barras_num": cod_num,
              "cod_bb": formatar_bb(cod_num),
              "compensacao_num": comp_num,
              "chave_agrupamento": chave,
              "encontrado": False
            })

          with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
            # --- FASE 1: ITAÚ ---
            if pdf_itau_files:
              for pdf_itau_file in pdf_itau_files:
                pdf_itau = fitz.open(stream=pdf_itau_file.read(), filetype="pdf")
                for num_pagina in range(len(pdf_itau)):
                  texto_bruto = pdf_itau[num_pagina].get_text()
                  texto_nums = extrair_numeros(texto_bruto)

                  for alvo in alvos:
                    if alvo["encontrado"]: continue

                    achou = False
                    usou_cod = False
                    usou_comp = False

                    if alvo["cod_barras_num"] and len(alvo["cod_barras_num"]) > 10 and alvo["cod_barras_num"] in texto_nums:
                      achou = True
                      usou_cod = True
                    elif not achou and alvo["compensacao_num"] and len(alvo["compensacao_num"]) > 4 and alvo["compensacao_num"] in texto_bruto:
                      achou = True
                      usou_comp = True

                    if achou:
                      eh_duplicado = contagem_chaves.get(alvo["chave_agrupamento"], 0) > 1
                      if eh_duplicado:
                        nome_final = f"COMPROVANTE DUPLICADO - {alvo['chave_agrupamento']} [Linha {alvo['linha_excel']}]"
                      else:
                        nome_final = gerar_nome_comprovante(alvo["razao_social"], mes_informado) if not alvo.get('valor_total') else gerar_nome_comprovante(alvo["razao_social"], mes_informado) + f"_{alvo.get('valor_total')}"
                      
                      nome_arquivo_zip = gerar_nome_unico(arquivos_gerados_nomes, nome_final)
                      
                      pdf_novo = fitz.open()
                      pdf_novo.insert_pdf(pdf_itau, from_page=num_pagina, to_page=num_pagina)
                      pdf_bytes = pdf_novo.tobytes()
                      pdf_novo.close()

                      zip_file.writestr(nome_arquivo_zip, pdf_bytes)

                      alvo["encontrado"] = True
                      if usou_cod: texto_nums = texto_nums.replace(alvo["cod_barras_num"], "X", 1)
                      if usou_comp: texto_bruto = texto_bruto.replace(alvo["compensacao_num"], "X", 1)
                pdf_itau.close()

            # --- FASE 2: BANCO DO BRASIL ---
            pendentes_bb = [a for a in alvos if not a["encontrado"]]
            if pdf_bb_files and pendentes_bb:
              for pdf_bb_file in pdf_bb_files:
                pdf_bb = fitz.open(stream=pdf_bb_file.read(), filetype="pdf")
                for num_pagina in range(len(pdf_bb)):
                  texto_norm = re.sub(r'\s+', ' ', pdf_bb[num_pagina].get_text())

                  for alvo in pendentes_bb:
                    if alvo["encontrado"]: continue
                    if alvo["cod_bb"] and len(alvo["cod_bb"]) > 10 and alvo["cod_bb"] in texto_norm:
                      eh_duplicado = contagem_chaves.get(alvo["chave_agrupamento"], 0) > 1
                      if eh_duplicado:
                        nome_final = f"COMPROVANTE DUPLICADO - {alvo['chave_agrupamento']} [Linha {alvo['linha_excel']}]"
                      else:
                        nome_final = gerar_nome_comprovante(alvo["razao_social"], mes_informado) if not alvo.get('valor_total') else gerar_nome_comprovante(alvo["razao_social"], mes_informado) + f"_{alvo.get('valor_total')}"
                      
                      nome_arquivo_zip = gerar_nome_unico(arquivos_gerados_nomes, nome_final)
                      
                      pdf_novo = fitz.open()
                      pdf_novo.insert_pdf(pdf_bb, from_page=num_pagina, to_page=num_pagina)
                      pdf_bytes = pdf_novo.tobytes()
                      pdf_novo.close()

                      zip_file.writestr(nome_arquivo_zip, pdf_bytes)
                      alvo["encontrado"] = True
                      texto_norm = texto_norm.replace(alvo["cod_bb"], "X", 1)
                pdf_bb.close()

          # --- RELATÓRIO ---
          resultados_agrupados = {}
          for a in alvos:
            k = a["chave_agrupamento"]
            if not k: continue
            if k not in resultados_agrupados:
              resultados_agrupados[k] = {"esperado": 0, "encontrado": 0, "linhas": []}
            resultados_agrupados[k]["esperado"] += 1
            if a["encontrado"]: resultados_agrupados[k]["encontrado"] += 1
            resultados_agrupados[k]["linhas"].append(a)

          houve_falha = False
          for k, dados in resultados_agrupados.items():
            esp = dados["esperado"]
            enc = dados["encontrado"]
            
            if esp > 1:
              if enc == esp:
                # CORREÇÃO: Variáveis k, enc e esp agora estão entre chaves {}
                log_msgs.append(f"🟢 [DUPLICADOS OK] Código {k}: {k} encontrados de {esp}.")
                relatorio_duplicados.append({"CÓDIGO/COMPENSAÇÃO": k, "ESPERADO (Planilha)": esp, "ENCONTRADO (PDF)": enc, "STATUS": "OK - Todos encontrados"})
              else:
                houve_falha = True
                # CORREÇÃO: Variáveis k, enc e esp agora estão entre chaves {}
                log_msgs.append(f"🔴 [DUPLICADO INCOMPLETO] Código {k}: {k} encontrados de {esp}.")
                relatorio_duplicados.append({"CÓDIGO/COMPENSAÇÃO": k, "ESPERADO (Planilha)": esp, "ENCONTRADO (PDF)": enc, "STATUS": "FALHA - Incompleto"})
                for lin in dados["linhas"]:
                  if not lin["encontrado"]:
                    nao_encontrados.append({"TIPO": "DUPLICADO FALTANTE", "LINHA EXCEL": lin["linha_excel"], "NOME ORIGINAL": lin['nome_original'], "CHAVE": k})
            elif esp == 1 and enc == 0:
              houve_falha = True
              lin = dados["linhas"][0]
              log_msgs.append(f"🔴 [NÃO ENCONTRADO] Linha {lin['linha_excel']} - {lin['nome_original']}")
              nao_encontrados.append({"TIPO": "FALHA ÚNICA", "LINHA EXCEL": lin["linha_excel"], "NOME ORIGINAL": lin['nome_original'], "CHAVE": k})

          # Salva os resultados na memória do Streamlit para não sumirem no Download
          excel_buffer = io.BytesIO()
          with pd.ExcelWriter(excel_buffer) as writer:
            if relatorio_duplicados:
              pd.DataFrame(relatorio_duplicados).to_excel(writer, sheet_name="Auditoria Duplicados", index=False)
            if nao_encontrados:
              pd.DataFrame(nao_encontrados).to_excel(writer, sheet_name="Faltantes", index=False)
            if not relatorio_duplicados and not nao_encontrados:
              pd.DataFrame([{"Aviso": "Nenhum erro"}]).to_excel(writer, sheet_name="Status", index=False)
          
          st.session_state['ext_zip'] = zip_buffer.getvalue()
          st.session_state['ext_excel'] = excel_buffer.getvalue()
          st.session_state['ext_logs'] = log_msgs
          st.session_state['ext_falhou'] = houve_falha
          st.session_state['ext_falhas_qtd'] = len(nao_encontrados)

  # Renderiza os botões e logs de Extração se estiverem na memória
  if "ext_zip" in st.session_state:
    st.divider()
    if st.session_state['ext_falhou']:
      st.error(f"⚠️ Concluído com ressalvas. {st.session_state['ext_falhas_qtd']} comprovantes não encontrados.")
    else:
      st.success("✅ Tudo certo! 100% dos arquivos encontrados.")

    with st.expander("Ver Log Detalhado da Extração", expanded=True):
        if not st.session_state['ext_logs']:
          st.write("Sem avisos pendentes.")
        else:
          for msg in st.session_state['ext_logs']:
            st.write(msg)

    col_d1, col_d2 = st.columns(2)
    with col_d1:
      st.download_button(label="📥 BAIXAR COMPROVANTES EXTRAÍDOS (.ZIP)", data=st.session_state['ext_zip'], file_name="Comprovantes_Extraidos.zip", mime="application/zip", use_container_width=True)
    with col_d2:
      st.download_button(label="📊 BAIXAR RELATÓRIO (.XLSX)", data=st.session_state['ext_excel'], file_name="Relatorio_Extracao.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)



# ABA 2 - MESCLAGEM

with tab2:
  st.subheader("Mesclar Guias e Comprovantes")
  st.markdown("Arraste todos os PDFs das Guias para o primeiro campo e os Comprovantes para o segundo.")

  col_m1, col_m2 = st.columns(2)
  with col_m1:
    guias_files = st.file_uploader("1. PDFs das GUIAS", type="pdf", accept_multiple_files=True, key="guias")
  with col_m2:
    comps_files = st.file_uploader("2. PDFs dos COMPROVANTES", type="pdf", accept_multiple_files=True, key="comps")

  if st.button("MESCLAR ARQUIVOS", use_container_width=True, type="primary", key="btn_merge"):
      if not guias_files or not comps_files:
        st.warning("⚠️ Adicione arquivos nas duas caixas para cruzar os dados.")
      else:
        with st.spinner("Cruzando dados e mesclando PDFs..."):
          log_merge = []
          relatorio_mesclagem = []
          zip_merge_buffer = io.BytesIO()
          arquivos_mesclados_nomes = set()

          # CORREÇÃO: \d{6} ao invés de \d6 (1900 seguido de 6 digitos exatos)
          padrao = re.compile(r'(1900\d{6})')

          guias_dict = {}
          for f in guias_files:
            match = padrao.search(f.name)
            if match:
              pid = match.group(1)
              if pid not in guias_dict: guias_dict[pid] = []
              guias_dict[pid].append(f)

          comps_dict = {}
          for f in comps_files:
            match = padrao.search(f.name)
            if match:
              pid = match.group(1)
              if pid not in comps_dict: comps_dict[pid] = []
              comps_dict[pid].append(f)

          mesclados_count = 0

          with zipfile.ZipFile(zip_merge_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
            for pid, lista_guias in guias_dict.items():
              lista_comps = comps_dict.get(pid, [])
              
              if lista_comps:
                doc_mesclado = fitz.open()
                
                for guia_file in lista_guias:
                  guia_file.seek(0)
                  pdf_g = fitz.open(stream=guia_file.read(), filetype="pdf")
                  doc_mesclado.insert_pdf(pdf_g)
                  pdf_g.close()
                  
                for comp_file in lista_comps:
                  comp_file.seek(0)
                  pdf_c = fitz.open(stream=comp_file.read(), filetype="pdf")
                  doc_mesclado.insert_pdf(pdf_c)
                  pdf_c.close()

                nome_arquivo_original = lista_comps[0].name 
                if nome_arquivo_original.lower().endswith('.pdf'):
                    nome_saida = nome_arquivo_original[:-4]
                else:
                    nome_saida = nome_arquivo_original
                    
                nome_arquivo_zip = gerar_nome_unico(arquivos_mesclados_nomes, nome_saida)
                
                pdf_bytes = doc_mesclado.tobytes()
                doc_mesclado.close()

                zip_file.writestr(nome_arquivo_zip, pdf_bytes)

                mesclados_count += 1
                # CORREÇÃO: Variável pid colocada entre chaves {}
                log_merge.append(f"🟢 [MESCLADO OK] Partida {pid}")
                relatorio_mesclagem.append({"PARTIDA (ID)": pid, "STATUS": "SUCESSO", "OBSERVAÇÃO": f"Uniu {len(lista_guias)} guia(s) e {len(lista_comps)} comprovante(s)."})
              else:
                # CORREÇÃO: Variável pid colocada entre chaves {}
                log_merge.append(f"🔴 [FALTA GUIA] Partida {pid}: Tem a Comprovante, mas faltou a Guia.")
                relatorio_mesclagem.append({"PARTIDA (ID)": pid, "STATUS": "FALHA", "OBSERVAÇÃO": "Tem o Comprovante, mas faltou a Guia."})

          for pid in comps_dict:
              if pid not in guias_dict:
                # CORREÇÃO: Variável pid colocada entre chaves {}
                log_merge.append(f"🔴 [FALTA COMPROVANTE] Partida {pid}: Tem Guia extraída, mas faltou o Comprovante.")
                relatorio_mesclagem.append({"PARTIDA (ID)": pid, "STATUS": "FALHA", "OBSERVAÇÃO": "Tem a Guia, mas faltou o Comprovante."})

          # Salva na memória
          excel_merge_buffer = io.BytesIO()
          with pd.ExcelWriter(excel_merge_buffer) as writer:
            if relatorio_mesclagem:
              pd.DataFrame(relatorio_mesclagem).to_excel(writer, index=False)
            else:
              pd.DataFrame([{"Aviso": "Nenhum arquivo processado"}]).to_excel(writer, index=False)
          
          st.session_state['mer_zip'] = zip_merge_buffer.getvalue()
          st.session_state['mer_excel'] = excel_merge_buffer.getvalue()
          st.session_state['mer_logs'] = log_merge
          st.session_state['mer_count'] = mesclados_count

  # Renderiza os botões e logs de Mesclagem se estiverem na memória
  if "mer_zip" in st.session_state:
    st.divider()
    st.success(f"Finalizado! {st.session_state['mer_count']} pacotes unidos com sucesso.")

    with st.expander("Ver Log Detalhado da Mesclagem", expanded=True):
        for msg in st.session_state['mer_logs']:
          st.write(msg)

    col_m1, col_m2 = st.columns(2)
    with col_m1:
      st.download_button(label="📥 BAIXAR PDFs JUNTOS (.ZIP)", data=st.session_state['mer_zip'], file_name="Guias_Mescladas.zip", mime="application/zip", use_container_width=True)
    with col_m2:
      st.download_button(label="📊 BAIXAR RELATÓRIO (.XLSX)", data=st.session_state['mer_excel'], file_name="Relatorio_Mesclagem.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
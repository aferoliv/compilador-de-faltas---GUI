# -*- coding: utf-8 -*-
"""
Compilador de Faltas – v5.1 (GUI com F5/atalhos e menu)
Igual à v5, mas com:
- Botão "Executar (F5)" também no topo
- Atalhos: F5, Ctrl+E, Ctrl+Enter para executar
- Menu Arquivo → Executar / Sair
- Janela maior e redimensionável (para evitar botão fora da tela)

Autor: ChatGPT (GPT-5 Thinking)
Data: 2025-09-07
"""
import os, re, csv, glob, json, logging, shutil, tempfile, threading, tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime, date
from collections import defaultdict, OrderedDict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

try:
    import pandas as pd
except Exception:
    pd = None

LOG_FILENAME = "compilador_faltas.log"

# ==================== util (iguais à v5) ====================
def matricula_to_number(matricula):
    """Converte matrícula para número, removendo prefixos não numéricos"""
    if not matricula:
        return ""
    # Extrai apenas os números da matrícula
    numeros = ''.join(filter(str.isdigit, str(matricula)))
    if numeros:
        return int(numeros)
    return matricula  # Retorna original se não houver números

def setup_logging(saida_dir: str):
    try:
        os.makedirs(saida_dir, exist_ok=True)
    except Exception:
        saida_dir = os.getcwd()
    log_path = os.path.join(saida_dir, LOG_FILENAME)
    logging.basicConfig(
        level=logging.DEBUG,  # Changed to DEBUG to see debug messages
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler()
        ]
    )
    logging.info("Log inicializado em: %s", log_path)

def guess_delimiter(sample: str) -> str:
    import csv as _csv
    try:
        dialect = _csv.Sniffer().sniff(sample, delimiters=',;\t|')
        return dialect.delimiter
    except Exception:
        return ';' if sample.count(';') > sample.count(',') else ','

def read_text_or_csv(path: str):
    encodings = ['utf-8-sig', 'utf-8', 'latin-1', 'cp1252']
    import csv as _csv
    for enc in encodings:
        try:
            with open(path, 'r', encoding=enc, newline='') as f:
                sample = f.read(4096); f.seek(0)
                delim = guess_delimiter(sample)
                reader = _csv.DictReader(f, delimiter=delim)
                if reader.fieldnames:
                    reader.fieldnames = [fn.strip().replace('\ufeff', '') for fn in reader.fieldnames]
                for row in reader:
                    clean = {}
                    for k, v in row.items():
                        if k is None: continue
                        clean[k.strip().replace('\ufeff','')] = v
                    yield clean
            logging.info("Arquivo %s lido com codificação %s e delimitador '%s'", os.path.basename(path), enc, delim)
            return
        except UnicodeDecodeError:
            continue
        except Exception as e:
            logging.warning("Falha ao ler %s com %s: %s", os.path.basename(path), enc, e)
            continue
    logging.error("Não foi possível ler o arquivo: %s", path)

from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment
def format_header(ws, row_idx: int):
    font = Font(bold=True, color="FFFFFF")
    fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    align = Alignment(horizontal="center", vertical="center")
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.font = font
        cell.fill = fill
        cell.alignment = align

def autofit_columns(ws, min_w=12, max_w=50):
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        max_len = 0
        for row in range(1, ws.max_row + 1):
            v = ws.cell(row=row, column=col).value
            if v is None: continue
            max_len = max(max_len, len(str(v)))
        ws.column_dimensions[letter].width = max(min_w, min(max_len + 2, max_w))

def _wb_finalize_sheet(ws, header_row=1):
    """Finaliza a formatação da planilha - apenas congelamento de painéis"""
    try:
        # Apenas congela o painel na primeira linha de dados
        ws.freeze_panes = ws.cell(row=header_row+1, column=1)
    except Exception as e:
        logging.warning("Erro ao congelar painel: %s", e)

import shutil, tempfile
def safe_save_workbook(wb, desired_path: str) -> str:
    if not desired_path.lower().endswith(".xlsx"):
        desired_path += ".xlsx"
    desired_dir = os.path.dirname(desired_path) or os.getcwd()
    try: os.makedirs(desired_dir, exist_ok=True)
    except Exception: pass
    base_name = os.path.basename(desired_path)
    with tempfile.TemporaryDirectory() as td:
        tmp_path = os.path.join(td, f"tmp_{base_name}")
        wb.save(tmp_path)
        try:
            if os.path.exists(desired_path):
                try: os.remove(desired_path)
                except Exception: pass
            shutil.move(tmp_path, desired_path)
            return desired_path
        except Exception as e:
            logging.warning("Falha/memória ao mover para %s: %s", desired_path, e)
        # fallback Desktop
        try:
            desktop = os.path.join(os.path.expanduser("~"), "Desktop")
            os.makedirs(desktop, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            alt_path = os.path.join(desktop, base_name.replace(".xlsx", f"_{stamp}.xlsx"))
            shutil.move(tmp_path, alt_path)
            return alt_path
        except Exception:
            alt_path2 = os.path.join(os.getcwd(), base_name)
            shutil.move(tmp_path, alt_path2)
            return alt_path2

def safe_save_csv(rows, headers, desired_path: str) -> str:
    import csv as _csv
    if not desired_path.lower().endswith(".csv"):
        desired_path += ".csv"
    desired_dir = os.path.dirname(desired_path) or os.getcwd()
    try: os.makedirs(desired_dir, exist_ok=True)
    except Exception: pass
    base_name = os.path.basename(desired_path)
    with tempfile.TemporaryDirectory() as td:
        tmp_path = os.path.join(td, f"tmp_{base_name}")
        with open(tmp_path, 'w', encoding='utf-8-sig', newline='') as f:
            w = _csv.writer(f, delimiter=';')
            w.writerow(headers)
            for r in rows:
                w.writerow(r)
        try:
            if os.path.exists(desired_path):
                try: os.remove(desired_path)
                except Exception: pass
            shutil.move(tmp_path, desired_path)
            return desired_path
        except Exception as e:
            logging.warning("Falha/memória ao mover CSV para %s: %s", desired_path, e)
        try:
            desktop = os.path.join(os.path.expanduser("~"), "Desktop")
            os.makedirs(desktop, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            alt_path = os.path.join(desktop, base_name.replace(".csv", f"_{stamp}.csv"))
            shutil.move(tmp_path, alt_path)
            return alt_path
        except Exception:
            alt_path2 = os.path.join(os.getcwd(), base_name)
            shutil.move(tmp_path, alt_path2)
            return alt_path2

# datas
def parse_user_date(text: str):
    if not text: return None
    text = text.strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y"):
        try: return datetime.strptime(text, fmt).date()
        except Exception: continue
    return None

def try_parse_date_from_filename(filename: str, regex_date: str | None):
    name = os.path.basename(filename)
    base = os.path.splitext(name)[0]
    if regex_date:
        m = re.search(regex_date, base)
        if m:
            txt = m.group(1) if m.groups() else m.group(0)
            for fmt in ("%Y-%m-%d","%d-%m-%Y","%d_%m_%Y","%Y%m%d","%d%m%Y","%d-%m-%Y_%H-%M-%S","%Y-%m-%d_%H-%M-%S"):
                try: return datetime.strptime(txt, fmt).strftime("%Y-%m-%d")
                except Exception: continue
            return txt
    for pat, fmt in [
        (r"(20\d{2}-\d{2}-\d{2})", "%Y-%m-%d"),
        (r"(20\d{2}\d{2}\d{2})", "%Y%m%d"),
        (r"(\d{2}-\d{2}-20\d{2})", "%d-%m-%Y"),
        (r"(\d{2}_\d{2}_20\d{2})", "%d_%m_%Y"),
    ]:
        m = re.search(pat, base)
        if m:
            txt = m.group(1)
            try:
                dt = datetime.strptime(txt, fmt)
                return dt.strftime("%Y-%m-%d")
            except Exception:
                pass
    return base

def dataid_to_date(data_id: str):
    if not data_id: return None
    for fmt in ("%Y-%m-%d","%d-%m-%Y","%d/%m/%Y","%Y/%m/%d","%Y%m%d","%d%m%Y"):
        try: return datetime.strptime(data_id, fmt).date()
        except Exception: continue
    m = re.search(r"(20\d{2}-\d{2}-\d{2})", data_id)
    if m:
        try: return datetime.strptime(m.group(1), "%Y-%m-%d").date()
        except Exception: return None
    return None

def format_output_date(data_id: str) -> str:
    """Formata data para exibição no XLSX como dd/mm/aa."""
    dt = dataid_to_date(data_id)
    if dt is None:
        return data_id or ""
    return dt.strftime("%d/%m/%y")

def parse_date_to_week(data_id: str):
    if not data_id: return ("","","")
    dt = dataid_to_date(data_id)
    if dt is None: return ("","",data_id)
    iso_year, iso_week, _ = dt.isocalendar()
    etiqueta = f"{iso_year}-W{iso_week:02d}"
    return (iso_year, iso_week, etiqueta)

def load_classlist(path: str):
    if path is None or not os.path.exists(path): return OrderedDict()
    ext = os.path.splitext(path)[1].lower(); dados = []
    try:
        logging.info("Carregando lista de turma: %s", path)
        if ext in (".csv",".txt"):
            with open(path, 'r', encoding='utf-8-sig', newline='') as f:
                sample = f.read(4096); f.seek(0)
                delim = guess_delimiter(sample)
                logging.info("Detectado delimitador: '%s'", delim)
                rdr = csv.DictReader(f, delimiter=delim); dados = list(rdr)
        elif ext in (".xlsx",".xls"):
            if pd is None: raise RuntimeError("Pandas não disponível para ler Excel.")
            df = pd.read_excel(path, dtype=str); dados = df.to_dict(orient="records")
            logging.info("Arquivo Excel lido com %d linhas", len(dados))
        else:
            raise RuntimeError("Formato de lista não suportado: %s" % ext)
        
        # Debug: mostrar primeiras linhas
        logging.info("Primeiras 3 linhas do arquivo:")
        for i, row in enumerate(dados[:3]):
            logging.info("  Linha %d: %s", i+1, dict(row))
        
        out = OrderedDict()
        for row in dados:
            keys = {str(k).strip().lower(): (row[k] if row[k] is not None else "") for k in row.keys() if k}
            mat = None
            for k in ("matrícula","matricula","id","registro","número de identificação","numero de identificacao"):
                if k in keys: 
                    mat = str(keys[k]).strip()
                    logging.info("Matrícula encontrada: %s (coluna: %s)", mat, k)
                    break
            
            nome = ""
            for k in ("nome","aluno","estudante"):
                if k in keys: 
                    nome = str(keys[k]).strip()
                    break
            
            # Se não encontrou nome completo, tenta combinar Nome + Sobrenome
            if not nome:
                nome_parts = []
                if 'nome' in keys and keys['nome']:
                    nome_parts.append(str(keys['nome']).strip())
                if 'sobrenome' in keys and keys['sobrenome']:
                    nome_parts.append(str(keys['sobrenome']).strip())
                if nome_parts:
                    nome = ' '.join(nome_parts)
            
            turma = ""
            for k in ("turma","classe","disciplina","curso","grupos","grupo"):
                if k in keys: 
                    turma = str(keys[k]).strip()
                    logging.info("Turma encontrada: %s (coluna: %s) para %s", turma, k, mat)
                    break
            
            if mat: 
                out[mat] = {
                    'nome': nome,
                    'turma': turma
                }
        logging.info("Lista de turma carregada: %d alunos", len(out)); return out
    except Exception as e:
        logging.error("Erro ao ler lista de turma '%s': %s", path, e); return OrderedDict()

# núcleo
class CompiladorFaltasCore:
    def __init__(self, pasta_arquivos: str, limiar_min: float = 45.0,
                 regex_data: str | None = None, lista_turma_path: str | None = None,
                 turma_padrao: str = "", regex_turma: str | None = None,
                 inicio=None, fim=None):
        self.pasta_arquivos = pasta_arquivos
        self.limiar = float(limiar_min)
        self.regex_data = regex_data
        self.lista_turma = load_classlist(lista_turma_path) if lista_turma_path else OrderedDict()
        self.turma_padrao = turma_padrao
        self.regex_turma = regex_turma
        self.inicio = inicio
        self.fim = fim

        self.dados_presenca = defaultdict(list)
        self.dados_permanencia = []
        self.datas_processadas = set()
        self.semanas_processadas = set()

    def _dentro_intervalo(self, data_id: str) -> bool:
        if self.inicio is None and self.fim is None:
            return True
        dt = dataid_to_date(data_id)
        if dt is None:
            logging.warning("Não foi possível inferir data para filtrar: '%s' (incluído mesmo assim).", data_id)
            return True
        if self.inicio and dt < self.inicio:
            return False
        if self.fim and dt > self.fim:
            return False
        return True

    def ler_arquivos(self):
        arquivos = sorted(glob.glob(os.path.join(self.pasta_arquivos, "*.txt")) +
                          glob.glob(os.path.join(self.pasta_arquivos, "*.csv")))
        if not arquivos:
            logging.warning("Nenhum arquivo .txt/.csv encontrado em: %s", self.pasta_arquivos); return
        logging.info("Encontrados %d arquivos para processar.", len(arquivos))
        for arq in arquivos:
            self._processar_arquivo(arq)

    def _processar_arquivo(self, path: str):
        nome = os.path.basename(path)
        data_id = try_parse_date_from_filename(nome, self.regex_data)
        if not self._dentro_intervalo(data_id):
            logging.info("Ignorando por fora do intervalo: %s", nome)
            return
        turma_from_name = self._try_parse_turma_from_filename(nome)
        for row in read_text_or_csv(path):
            if row is None: continue
            self._processar_linha(row, data_id, turma_from_name)

    def _try_parse_turma_from_filename(self, filename: str) -> str:
        base = os.path.splitext(os.path.basename(filename))[0]
        if self.regex_turma:
            m = re.search(self.regex_turma, base)
            if m: return m.group(1) if m.groups() else m.group(0)
        return ""

    def _processar_linha(self, linha: dict, data_id: str, turma_from_name: str):
        try:
            logging.debug("DEBUG _processar_linha: Iniciando processamento da linha: %s", linha)
            
            matricula = None
            for key in ('Matrícula','Matricula','matrícula','matricula','ID','id','Registro','registro'):
                if key in linha and linha[key]: matricula = str(linha[key]).strip(); break
            logging.debug("DEBUG _processar_linha: Matrícula encontrada: %s", matricula)
            if not matricula: return

            nome = ""
            for key in ('Nome','nome','Aluno','aluno','Estudante','estudante'):
                if key in linha and linha[key]: nome = str(linha[key]).strip(); break
            logging.debug("DEBUG _processar_linha: Nome encontrado: %s", nome)
            
            # Se não encontrou nome, busca na lista de turma
            if not nome and self.lista_turma and matricula in self.lista_turma: 
                logging.debug("DEBUG _processar_linha: Buscando nome na lista_turma para matrícula %s", matricula)
                if isinstance(self.lista_turma[matricula], dict):
                    nome = self.lista_turma[matricula].get('nome', '')
                    logging.debug("DEBUG _processar_linha: Nome encontrado na lista_turma (dict): %s", nome)
                else:
                    nome = str(self.lista_turma[matricula])  # compatibilidade com formato antigo
                    logging.debug("DEBUG _processar_linha: Nome encontrado na lista_turma (str): %s", nome)
            
            # Se ainda não encontrou nome, tenta buscar com correspondência numérica
            if not nome and self.lista_turma:
                # Tenta buscar a matrícula com prefixo "ES"
                matricula_com_es = f"ES{matricula}"
                if matricula_com_es in self.lista_turma:
                    logging.debug("DEBUG _processar_linha: Tentando busca de nome com prefixo ES: %s", matricula_com_es)
                    if isinstance(self.lista_turma[matricula_com_es], dict):
                        nome = self.lista_turma[matricula_com_es].get('nome', '')
                        logging.debug("DEBUG _processar_linha: Nome encontrado com prefixo ES: %s", nome)
                
                # Se ainda não encontrou, tenta correspondência numérica
                if not nome:
                    for mat_lista, dados_lista in self.lista_turma.items():
                        mat_lista_limpa = ''.join(filter(str.isdigit, str(mat_lista)))
                        matricula_limpa = ''.join(filter(str.isdigit, str(matricula)))
                        
                        if mat_lista_limpa == matricula_limpa and mat_lista_limpa:
                            logging.debug("DEBUG _processar_linha: Correspondência de nome encontrada: %s ↔ %s", matricula, mat_lista)
                            if isinstance(dados_lista, dict):
                                nome = dados_lista.get('nome', '')
                                logging.debug("DEBUG _processar_linha: Nome encontrado por correspondência numérica: %s", nome)
                                break

            turma = ""
            for key in ('Turma','turma','Classe','classe','Disciplina','disciplina','Grupos','grupos','Grupo','grupo'):
                if key in linha and linha[key]: turma = str(linha[key]).strip(); break
            logging.debug("DEBUG _processar_linha: Turma encontrada diretamente na linha: %s", turma)
            
            # Se não encontrou turma, busca na lista de turma
            if not turma and self.lista_turma and matricula in self.lista_turma:
                logging.debug("DEBUG _processar_linha: Buscando turma na lista_turma para matrícula %s", matricula)
                if isinstance(self.lista_turma[matricula], dict):
                    turma = self.lista_turma[matricula].get('turma', '')
                    logging.debug("DEBUG _processar_linha: Turma encontrada na lista_turma: %s", turma)
            
            # Se ainda não encontrou, tenta buscar sem prefixos (ES, etc.)
            if not turma and self.lista_turma:
                # Tenta buscar a matrícula com prefixo "ES"
                matricula_com_es = f"ES{matricula}"
                if matricula_com_es in self.lista_turma:
                    logging.debug("DEBUG _processar_linha: Tentando busca com prefixo ES: %s", matricula_com_es)
                    if isinstance(self.lista_turma[matricula_com_es], dict):
                        turma = self.lista_turma[matricula_com_es].get('turma', '')
                        logging.debug("DEBUG _processar_linha: Turma encontrada com prefixo ES: %s", turma)
                
                # Se ainda não encontrou, tenta buscar removendo prefixos da lista
                if not turma:
                    for mat_lista, dados_lista in self.lista_turma.items():
                        # Remove prefixos como ES, UFV, etc. para comparar só os números
                        mat_lista_limpa = ''.join(filter(str.isdigit, str(mat_lista)))
                        matricula_limpa = ''.join(filter(str.isdigit, str(matricula)))
                        
                        if mat_lista_limpa == matricula_limpa and mat_lista_limpa:
                            logging.debug("DEBUG _processar_linha: Correspondência encontrada: %s ↔ %s", matricula, mat_lista)
                            if isinstance(dados_lista, dict):
                                turma = dados_lista.get('turma', '')
                                logging.debug("DEBUG _processar_linha: Turma encontrada por correspondência numérica: %s", turma)
                                break
            
            # Se ainda não tem turma, usa turma do nome do arquivo ou padrão
            if not turma: 
                turma = turma_from_name or self.turma_padrao or ""
                logging.debug("DEBUG _processar_linha: Usando turma padrão/arquivo: %s", turma)
            
            # Log para debug - pode remover depois
            if not turma:
                logging.debug("Turma vazia para matrícula %s. Colunas disponíveis: %s", matricula, list(linha.keys()))

            permanencia_str = None
            for key in ('Permanencia','Permanência','permanencia','permanência','Tempo','tempo','Permanência (min)','Permanencia (min)'):
                if key in linha:
                    permanencia_str = linha[key]
                    break
            if permanencia_str is None or str(permanencia_str).strip() == "": return
            try:
                permanencia = float(str(permanencia_str).replace(',', '.'))
            except Exception:
                m = re.search(r"[\d,.]+", str(permanencia_str)); permanencia = float(m.group(0).replace(',', '.')) if m else 0.0

            entrada = ""
            for key in ('Entrada','entrada','Hora','hora','CheckIn','checkin','Início','inicio','Inicio'):
                if key in linha and linha[key]: entrada = str(linha[key]).strip(); break

            saida = ""
            for key in ('Saída','saida','Saida','CheckOut','checkout','Fim','fim','Término','termino','Termino'):
                if key in linha and linha[key]: saida = str(linha[key]).strip(); break

            ano_iso, semana_iso, etiqueta = parse_date_to_week(data_id)
            if data_id: self.datas_processadas.add(data_id)
            if etiqueta: self.semanas_processadas.add(etiqueta)

            if permanencia > 0:
                rec = {
                    'matricula': matricula,
                    'nome': nome,
                    'data': data_id,
                    'entrada': entrada,
                    'saida': saida,
                    'tempo_permanencia': permanencia,
                    'turma': turma,
                    'ano_iso': ano_iso,
                    'semana_iso': semana_iso,
                    'etiqueta_semana': etiqueta
                }
                logging.debug("DEBUG _processar_linha: Record criado: %s", rec)
                self.dados_permanencia.append(rec)
                if permanencia >= self.limiar:
                    presenca_rec = {'data': data_id,'nome': nome,'turma': turma,
                                   'tempo_permanencia': permanencia,'presente': True}
                    logging.debug("DEBUG _processar_linha: Record de presença criado: %s", presenca_rec)
                    self.dados_presenca[matricula].append(presenca_rec)
        except Exception as e:
            logging.warning("Erro ao processar linha: %s | Erro: %s", linha, e)

    def _gerar_resumo_presencas(self, wb):
        ws = wb.create_sheet("Resumo de Presenças")
        total_semanas = len(self.semanas_processadas)
        ws.append(["Semanas avaliadas", total_semanas])
        ws.append([
            "Matrícula",
            "Nome",
            "Turma",
            "Número de Presenças (≥ {} min)".format(self.limiar),
            "Semanas sem presença"
        ])
        resumo_rows = []
        for matricula in self.dados_presenca.keys():
            presencas = self.dados_presenca[matricula]; num = len(presencas)
            nome = presencas[0].get('nome',"") if presencas else ""
            turma = presencas[0].get('turma',"") if presencas else ""
            semanas_com_presenca = set()
            for p in presencas:
                _, _, etiqueta = parse_date_to_week(p.get('data', ''))
                if etiqueta:
                    semanas_com_presenca.add(etiqueta)
            semanas_sem_presenca = max(0, total_semanas - len(semanas_com_presenca))
            
            # Se não tem nome/turma, busca na lista de referência
            if not nome and self.lista_turma and matricula in self.lista_turma:
                if isinstance(self.lista_turma[matricula], dict):
                    nome = self.lista_turma[matricula].get('nome', '')
                else:
                    nome = str(self.lista_turma[matricula])
            
            if not turma and self.lista_turma and matricula in self.lista_turma:
                if isinstance(self.lista_turma[matricula], dict):
                    turma = self.lista_turma[matricula].get('turma', '')

            resumo_rows.append((turma, matricula, nome, num, semanas_sem_presenca))

        def _matricula_sort_key(mat):
            nums = ''.join(filter(str.isdigit, str(mat)))
            if nums:
                return (0, int(nums))
            return (1, str(mat))

        for turma, matricula, nome, num, semanas_sem_presenca in sorted(
            resumo_rows,
            key=lambda x: ((x[0] or "").casefold(), _matricula_sort_key(x[1]))
        ):
            ws.append([matricula_to_number(matricula), nome, turma, num, semanas_sem_presenca])

        format_header(ws, 2)
        autofit_columns(ws)
        _wb_finalize_sheet(ws, header_row=2)
        return ws

    def _gerar_detalhamento(self, wb):
        ws = wb.create_sheet("Detalhamento de Permanência")
        ws.append(["Matrícula","Nome","Turma","Data","Ano ISO","Semana ISO","Semana (ISO-YYYY-Www)","Entrada","Saída","Tempo de Permanência (min)"])
        for reg in sorted(self.dados_permanencia, key=lambda x: (x['turma'], x['matricula'], str(x['data']))):
            ws.append([matricula_to_number(reg['matricula']), reg['nome'], reg.get('turma',''), format_output_date(reg['data']), reg.get('ano_iso',''), reg.get('semana_iso',''),
                       reg.get('etiqueta_semana',''), reg.get('entrada',''), reg.get('saida',''), round(reg['tempo_permanencia'],2)])
        format_header(ws, 1)
        for col in (4,5,6,7,8,10):
            for r in range(2, ws.max_row+1): ws.cell(row=r, column=col).alignment = Alignment(horizontal="center")
        autofit_columns(ws); _wb_finalize_sheet(ws, header_row=1); return ws

    def _gerar_mapa_presencas(self, wb):
        logging.debug("DEBUG _gerar_mapa_presencas: Iniciando geração do mapa de presenças")
        datas = sorted(self.datas_processadas)
        datas_formatadas = [format_output_date(d) for d in datas]
        alunos = sorted(set(list(self.dados_presenca.keys()) + [d['matricula'] for d in self.dados_permanencia]))
        logging.debug("DEBUG _gerar_mapa_presencas: %d alunos encontrados: %s", len(alunos), alunos[:5])
        
        pres_set = set(); nome_por_mat = {}; turma_por_mat = {}
        
        # Coletar nomes e turmas dos dados processados
        for mat, entradas in self.dados_presenca.items():
            for e in entradas:
                pres_set.add((mat, e['data']))
                if e.get('turma'): 
                    turma_por_mat[mat] = e['turma']
                    logging.debug("DEBUG _gerar_mapa_presencas: Turma obtida de dados_presenca para %s: %s", mat, e['turma'])
                if e.get('nome'): nome_por_mat[mat] = e['nome']
        for r in self.dados_permanencia:
            if r.get('nome') and r['matricula'] not in nome_por_mat: nome_por_mat[r['matricula']] = r['nome']
            if r.get('turma') and r['matricula'] not in turma_por_mat: 
                turma_por_mat[r['matricula']] = r['turma']
                logging.debug("DEBUG _gerar_mapa_presencas: Turma obtida de dados_permanencia para %s: %s", r['matricula'], r['turma'])
        
        logging.debug("DEBUG _gerar_mapa_presencas: Turmas coletadas até agora: %s", turma_por_mat)
        
        # Completar dados faltantes consultando a lista de turma
        for mat in alunos:
            if mat not in nome_por_mat or not nome_por_mat[mat]:
                if self.lista_turma and mat in self.lista_turma:
                    if isinstance(self.lista_turma[mat], dict):
                        nome_por_mat[mat] = self.lista_turma[mat].get('nome', '')
                        logging.debug("DEBUG _gerar_mapa_presencas: Nome obtido da lista_turma para %s: %s", mat, nome_por_mat[mat])
                    else:
                        nome_por_mat[mat] = str(self.lista_turma[mat])
                        logging.debug("DEBUG _gerar_mapa_presencas: Nome obtido da lista_turma (str) para %s: %s", mat, nome_por_mat[mat])
                
                # Se ainda não encontrou nome, tenta correspondência numérica
                if mat not in nome_por_mat or not nome_por_mat[mat]:
                    # Tenta buscar a matrícula com prefixo "ES"
                    matricula_com_es = f"ES{mat}"
                    if self.lista_turma and matricula_com_es in self.lista_turma:
                        logging.debug("DEBUG _gerar_mapa_presencas: Tentando busca de nome com prefixo ES para %s: %s", mat, matricula_com_es)
                        if isinstance(self.lista_turma[matricula_com_es], dict):
                            nome_por_mat[mat] = self.lista_turma[matricula_com_es].get('nome', '')
                            logging.debug("DEBUG _gerar_mapa_presencas: Nome encontrado com prefixo ES para %s: %s", mat, nome_por_mat[mat])
                    
                    # Se ainda não encontrou, tenta correspondência numérica
                    if mat not in nome_por_mat or not nome_por_mat[mat]:
                        if self.lista_turma:
                            for mat_lista, dados_lista in self.lista_turma.items():
                                mat_lista_limpa = ''.join(filter(str.isdigit, str(mat_lista)))
                                mat_limpa = ''.join(filter(str.isdigit, str(mat)))
                                
                                if mat_lista_limpa == mat_limpa and mat_limpa:
                                    logging.debug("DEBUG _gerar_mapa_presencas: Correspondência de nome encontrada para %s ↔ %s", mat, mat_lista)
                                    if isinstance(dados_lista, dict):
                                        nome_por_mat[mat] = dados_lista.get('nome', '')
                                        logging.debug("DEBUG _gerar_mapa_presencas: Nome encontrado por correspondência numérica para %s: %s", mat, nome_por_mat[mat])
                                        break
            
            if mat not in turma_por_mat or not turma_por_mat[mat]:
                if self.lista_turma and mat in self.lista_turma:
                    if isinstance(self.lista_turma[mat], dict):
                        turma_encontrada = self.lista_turma[mat].get('turma', '')
                        turma_por_mat[mat] = turma_encontrada
                        logging.debug("DEBUG _gerar_mapa_presencas: Turma obtida da lista_turma para %s: %s", mat, turma_encontrada)
                
                # Se ainda não encontrou, tenta buscar com prefixos/correspondência numérica
                if mat not in turma_por_mat or not turma_por_mat[mat]:
                    # Tenta buscar a matrícula com prefixo "ES"
                    matricula_com_es = f"ES{mat}"
                    if self.lista_turma and matricula_com_es in self.lista_turma:
                        logging.debug("DEBUG _gerar_mapa_presencas: Tentando busca com prefixo ES para %s: %s", mat, matricula_com_es)
                        if isinstance(self.lista_turma[matricula_com_es], dict):
                            turma_encontrada = self.lista_turma[matricula_com_es].get('turma', '')
                            turma_por_mat[mat] = turma_encontrada
                            logging.debug("DEBUG _gerar_mapa_presencas: Turma encontrada com prefixo ES para %s: %s", mat, turma_encontrada)
                    
                    # Se ainda não encontrou, tenta correspondência numérica
                    if mat not in turma_por_mat or not turma_por_mat[mat]:
                        if self.lista_turma:
                            for mat_lista, dados_lista in self.lista_turma.items():
                                # Remove prefixos para comparar só os números
                                mat_lista_limpa = ''.join(filter(str.isdigit, str(mat_lista)))
                                mat_limpa = ''.join(filter(str.isdigit, str(mat)))
                                
                                if mat_lista_limpa == mat_limpa and mat_limpa:
                                    logging.debug("DEBUG _gerar_mapa_presencas: Correspondência numérica encontrada para %s ↔ %s", mat, mat_lista)
                                    if isinstance(dados_lista, dict):
                                        turma_encontrada = dados_lista.get('turma', '')
                                        turma_por_mat[mat] = turma_encontrada
                                        logging.debug("DEBUG _gerar_mapa_presencas: Turma encontrada por correspondência numérica para %s: %s", mat, turma_encontrada)
                                        break
        
        logging.debug("DEBUG _gerar_mapa_presencas: Turmas finais: %s", turma_por_mat)
        
        ws = wb.create_sheet("Mapa de Presenças")
        header = ["Matrícula","Nome","Turma"] + datas_formatadas + ["Total Presenças","Total Faltas","% Presença"]; ws.append(header)
        for mat in alunos:
            nome = nome_por_mat.get(mat, ""); turma = turma_por_mat.get(mat, "")
            logging.debug("DEBUG _gerar_mapa_presencas: Escrevendo linha para matrícula %s - Nome: %s, Turma: %s", mat, nome, turma)
            linha = [matricula_to_number(mat), nome, turma]; pres_count = 0
            for d in datas:
                presenca = 'P' if (mat, d) in pres_set else 'F'
                if presenca == 'P': pres_count += 1
                linha.append(presenca)
            total_datas = len(datas); faltas = total_datas - pres_count if total_datas > 0 else 0
            perc = (pres_count/total_datas)*100 if total_datas > 0 else 0.0; linha += [pres_count, faltas, round(perc,1)]
            ws.append(linha)
        format_header(ws, 1)
        for col_idx in range(4, 4 + len(datas) + 3):
            for row_idx in range(2, ws.max_row + 1): ws.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="center")
        autofit_columns(ws); _wb_finalize_sheet(ws, header_row=1); return ws

    def _gerar_datas(self, wb):
        ws = wb.create_sheet("Datas Processadas"); ws.append(["#","Identificador de Data/Arquivo"])
        for i, d in enumerate(sorted(self.datas_processadas), start=1): ws.append([i, format_output_date(d)])
        format_header(ws, 1); autofit_columns(ws); _wb_finalize_sheet(ws, header_row=1); return ws

    def _gerar_pivot_semanal(self, wb):
        semanas = sorted([r['etiqueta_semana'] for r in self.dados_permanencia if r.get('etiqueta_semana')])
        semanas = sorted(list(set(semanas)))
        soma = defaultdict(lambda: defaultdict(float)); meta = {}
        for r in self.dados_permanencia:
            sem = r.get('etiqueta_semana',''); 
            if not sem: continue
            key = (r.get('turma',''), r['matricula'], r.get('nome',''))
            soma[key][sem] += float(r.get('tempo_permanencia', 0.0)); meta[key] = key
        ws = wb.create_sheet("Permanência por Semana")
        header = ["Turma","Matrícula","Nome"] + semanas + ["Total (min)"]; ws.append(header)
        for key in sorted(meta.keys(), key=lambda x: (x[0], x[1])):
            turma, mat, nome = key; linha = [turma, matricula_to_number(mat), nome]; total = 0.0
            for s in semanas:
                val = round(soma[key].get(s, 0.0), 2); total += val; linha.append(val)
            linha.append(round(total,2)); ws.append(linha)
        format_header(ws, 1)
        for col_idx in range(4, 4 + len(semanas) + 1):
            for row_idx in range(2, ws.max_row + 1): ws.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="center")
        autofit_columns(ws); _wb_finalize_sheet(ws, header_row=1); return ws

    def export_csv_concatenado(self, desired_csv_path: str | None) -> str:
        headers = ["Matrícula","Nome","Turma","Data","Semana ISO","Entrada","Saída","Tempo de Permanência (min)"]
        rows = []        
        for reg in sorted(self.dados_permanencia, key=lambda x: (x['turma'], x['matricula'], str(x['data']))):
            rows.append([
                matricula_to_number(reg['matricula']),
                reg.get('nome',''),
                reg.get('turma',''),
                reg.get('data',''),
                reg.get('semana_iso',''),
                reg.get('entrada',''),
                reg.get('saida',''),
                round(reg.get('tempo_permanencia',0.0),2)
            ])
        if desired_csv_path is None:
            desired_csv_path = os.path.join(self.pasta_arquivos, "relatorios_faltas_v5.csv")
        final_csv = safe_save_csv(rows, headers, desired_csv_path)
        logging.info("CSV salvo em: %s", final_csv)
        return final_csv

    def gerar_relatorios(self, arquivo_saida_xlsx: str | None = None, arquivo_saida_csv: str | None = None, gerar_csv: bool = True):
        if arquivo_saida_xlsx is None:
            arquivo_saida_xlsx = os.path.join(self.pasta_arquivos, "relatorios_faltas_v5.xlsx")
        
        # Verificar se há dados de turma disponíveis
        turmas_encontradas = any(r.get('turma') for r in self.dados_permanencia)
        if not turmas_encontradas and not self.lista_turma:
            logging.warning("⚠️  ATENÇÃO: Nenhuma informação de turma encontrada!")
            logging.warning("   Para incluir turmas nos relatórios:")
            logging.warning("   1. Carregue um arquivo com lista de alunos no campo 'Lista de turma'")
            logging.warning("   2. Ou defina uma 'Turma padrão'")
            logging.warning("   3. Ou use 'Regex Turma' para extrair do nome dos arquivos")
        elif not turmas_encontradas and self.lista_turma:
            logging.warning("⚠️  ATENÇÃO: Lista de turma carregada, mas as matrículas não correspondem!")
            logging.warning("   Verifique se as matrículas na lista coincidem com as dos arquivos de permanência")
        
        csv_final = ""
        if gerar_csv:
            csv_final = self.export_csv_concatenado(arquivo_saida_csv)
        logging.info("Gerando XLSX: %s", arquivo_saida_xlsx)
        wb = Workbook()
        std = wb.active
        if std is not None:
            wb.remove(std)
        self._gerar_resumo_presencas(wb)
        self._gerar_detalhamento(wb)
        self._gerar_mapa_presencas(wb)
        self._gerar_datas(wb)
        self._gerar_pivot_semanal(wb)
        xlsx_final = safe_save_workbook(wb, arquivo_saida_xlsx)
        logging.info("✅ Excel salvo em: %s", xlsx_final)
        return xlsx_final, csv_final

    def processar(self, arquivo_saida_xlsx: str | None = None, arquivo_saida_csv: str | None = None, gerar_csv: bool = True):
        logging.info("=== COMPILADOR DE FALTAS v5.1 (Core) ===")
        self.ler_arquivos()
        logging.info("Datas: %d | Semanas: %d | Registros permanência: %d",
                     len(self.datas_processadas), len(self.semanas_processadas), len(self.dados_permanencia))
        return self.gerar_relatorios(arquivo_saida_xlsx, arquivo_saida_csv, gerar_csv=gerar_csv)

# ==================== GUI ====================
class AppGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Compilador de Faltas – v5.1 (GUI)")
        self.geometry("860x480")
        self.minsize(760, 380)
        self.resizable(True, True)
        
        # Variável para armazenar a pasta de saída
        self._pasta_saida = None
        self._is_running = False

        # Menu
        menubar = tk.Menu(self)
        menu_arq = tk.Menu(menubar, tearoff=0)
        menu_arq.add_command(label="Executar\tF5", command=self._run, accelerator="F5")
        menu_arq.add_separator()
        menu_arq.add_command(label="Sair", command=self.destroy)
        menubar.add_cascade(label="Arquivo", menu=menu_arq)
        self.config(menu=menubar)

        # Atalhos
        self.bind("<F5>", lambda e: self._run())
        self.bind("<Control-e>", lambda e: self._run())
        self.bind("<Control-Return>", lambda e: self._run())

        # Top execute button
        frame_topbtn = tk.Frame(self); frame_topbtn.pack(fill="x", padx=16, pady=(12, 0))
        self.btn_run_top = tk.Button(frame_topbtn, text="Executar (F5)", command=self._run)
        self.btn_run_top.pack(side="left")

        # Pasta de entrada
        tk.Label(self, text="Pasta com arquivos .txt/.csv de entrada:").pack(anchor="w", padx=16, pady=(12, 4))
        frame1 = tk.Frame(self); frame1.pack(fill="x", padx=16)
        self.var_pasta = tk.StringVar()
        tk.Entry(frame1, textvariable=self.var_pasta).pack(side="left", fill="x", expand=True)
        tk.Button(frame1, text="Procurar...", command=self._browse_pasta).pack(side="left", padx=(8,0))

        # Lista de turma (opcional)
        tk.Label(self, text="Lista de turma (CSV/XLSX) – opcional:").pack(anchor="w", padx=16, pady=(12, 4))
        frame2 = tk.Frame(self); frame2.pack(fill="x", padx=16)
        self.var_lista = tk.StringVar()
        tk.Entry(frame2, textvariable=self.var_lista).pack(side="left", fill="x", expand=True)
        tk.Button(frame2, text="Procurar...", command=self._browse_lista).pack(side="left", padx=(8,0))

        # Regex data / turma (opcionais)
        frame_regex = tk.Frame(self); frame_regex.pack(fill="x", padx=16, pady=(12, 4))
        tk.Label(frame_regex, text="Regex Data (opcional):").grid(row=0, column=0, sticky="w")
        self.var_regex_data = tk.StringVar()
        tk.Entry(frame_regex, textvariable=self.var_regex_data, width=28).grid(row=0, column=1, sticky="w", padx=(8,16))
        tk.Label(frame_regex, text="Regex Turma (opcional):").grid(row=0, column=2, sticky="w")
        self.var_regex_turma = tk.StringVar()
        tk.Entry(frame_regex, textvariable=self.var_regex_turma, width=24).grid(row=0, column=3, sticky="w", padx=(8,0))

        # Limiar e turma padrão
        frame_opts = tk.Frame(self); frame_opts.pack(fill="x", padx=16, pady=(8, 4))
        tk.Label(frame_opts, text="Limiar (min):").grid(row=0, column=0, sticky="w")
        self.var_limiar = tk.StringVar(value="45")
        tk.Entry(frame_opts, textvariable=self.var_limiar, width=8).grid(row=0, column=1, sticky="w", padx=(6,16))
        tk.Label(frame_opts, text="Turma padrão (se não houver):").grid(row=0, column=2, sticky="w")
        self.var_turma = tk.StringVar(value="")
        tk.Entry(frame_opts, textvariable=self.var_turma, width=18).grid(row=0, column=3, sticky="w", padx=(6,0))

        # Intervalo de datas
        frame_dates = tk.Frame(self); frame_dates.pack(fill="x", padx=16, pady=(8, 4))
        tk.Label(frame_dates, text="Data Início (dd/mm/aa):").grid(row=0, column=0, sticky="w")
        self.var_inicio = tk.StringVar(value="")
        tk.Entry(frame_dates, textvariable=self.var_inicio, width=12).grid(row=0, column=1, sticky="w", padx=(6,16))
        tk.Label(frame_dates, text="Data Fim (dd/mm/aa):").grid(row=0, column=2, sticky="w")
        self.var_fim = tk.StringVar(value="")
        tk.Entry(frame_dates, textvariable=self.var_fim, width=12).grid(row=0, column=3, sticky="w", padx=(6,0))
        tk.Label(frame_dates, text="(deixe em branco para não filtrar)").grid(row=0, column=4, sticky="w", padx=(12,0))

        # Saída (arquivos)
        tk.Label(self, text="Salvar XLSX como:").pack(anchor="w", padx=16, pady=(12, 4))
        frame3 = tk.Frame(self); frame3.pack(fill="x", padx=16)
        self.var_saida_xlsx = tk.StringVar(value="")
        tk.Entry(frame3, textvariable=self.var_saida_xlsx).pack(side="left", fill="x", expand=True)
        tk.Button(frame3, text="Escolher...", command=self._browse_saida_xlsx).pack(side="left", padx=(8,0))

        # Botões de baixo
        frame_btn = tk.Frame(self); frame_btn.pack(fill="x", padx=16, pady=16)
        self.btn_run_bottom = tk.Button(frame_btn, text="Executar (F5)", command=self._run)
        self.btn_run_bottom.pack(side="left")
        tk.Button(frame_btn, text="Sair", command=self.destroy).pack(side="right")

        # Indicador de atividade
        frame_status = tk.Frame(self)
        frame_status.pack(fill="x", padx=16, pady=(0, 10))
        self.var_status = tk.StringVar(value="Status: pronto")
        tk.Label(frame_status, textvariable=self.var_status, anchor="w").pack(side="left", fill="x", expand=True)
        self.progress = ttk.Progressbar(frame_status, mode="indeterminate", length=180)
        self.progress.pack(side="right")

    def _set_running_ui(self, running: bool):
        self._is_running = running
        if running:
            self.var_status.set("Status: processando...")
            self.progress.start(10)
            self.btn_run_top.config(state="disabled")
            self.btn_run_bottom.config(state="disabled")
        else:
            self.progress.stop()
            self.var_status.set("Status: pronto")
            self.btn_run_top.config(state="normal")
            self.btn_run_bottom.config(state="normal")

    def _on_run_success(self, xlsx_path: str):
        self._set_running_ui(False)
        self.var_status.set("Status: concluido")
        messagebox.showinfo("Concluído", f"Relatório gerado!\nXLSX:\n{xlsx_path}")

    def _on_run_error(self, err_msg: str):
        self._set_running_ui(False)
        self.var_status.set("Status: erro")
        messagebox.showerror("Erro", f"Ocorreu um erro ao gerar o relatório:\n{err_msg}")

    def _run_worker(self, pasta, limiar, regex_data, lista, turma_padrao, regex_turma, inicio, fim, saida_xlsx):
        try:
            setup_logging(pasta)
            comp = CompiladorFaltasCore(
                pasta_arquivos=pasta,
                limiar_min=limiar,
                regex_data=regex_data,
                lista_turma_path=lista,
                turma_padrao=turma_padrao,
                regex_turma=regex_turma,
                inicio=inicio,
                fim=fim
            )
            xlsx_path, _ = comp.processar(arquivo_saida_xlsx=saida_xlsx, arquivo_saida_csv=None, gerar_csv=False)
            self.after(0, lambda: self._on_run_success(xlsx_path))
        except Exception as e:
            logging.exception("Falha ao processar: %s", e)
            self.after(0, lambda: self._on_run_error(str(e)))

    def _browse_pasta(self):
        folder = filedialog.askdirectory(title="Selecione a pasta com os .txt/.csv")
        if folder: 
            self.var_pasta.set(folder)
            # Atualiza automaticamente os caminhos de saída para a mesma pasta
            self._update_output_paths(folder)
    
    def _update_output_paths(self, folder):
        """Atualiza os caminhos de saída para usar a pasta selecionada"""
        if folder:
            # Mostra apenas o nome do arquivo, sem o caminho
            self.var_saida_xlsx.set("relatorios_faltas_v5.xlsx")
            # Armazena a pasta internamente para uso posterior
            self._pasta_saida = folder

    def _browse_lista(self):
        fpath = filedialog.askopenfilename(title="Selecione a lista de turma (CSV/XLSX)",
                                           filetypes=[("Planilhas", "*.csv;*.xlsx;*.xls"), ("Todos", "*.*")])
        if fpath: self.var_lista.set(fpath)

    def _browse_saida_xlsx(self):
        pasta_entrada = self.var_pasta.get().strip()
        initial_dir = pasta_entrada if pasta_entrada and os.path.exists(pasta_entrada) else None
        filename = self.var_saida_xlsx.get() or "relatorios_faltas_v5.xlsx"
        
        fpath = filedialog.asksaveasfilename(
            title="Salvar relatório XLSX como",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=os.path.basename(filename),
            initialdir=initial_dir
        )
        if fpath: self.var_saida_xlsx.set(fpath)

    def _run(self):
        if self._is_running:
            return

        pasta = self.var_pasta.get().strip()
        if not pasta or not os.path.exists(pasta):
            messagebox.showerror("Erro", "Informe uma pasta válida de entrada.")
            return
        try:
            limiar = float(self.var_limiar.get().strip() or "45")
        except Exception:
            messagebox.showerror("Erro", "Limiar inválido. Use um número (ex.: 45).")
            return

        lista = self.var_lista.get().strip() or None
        regex_data = self.var_regex_data.get().strip() or None
        regex_turma = self.var_regex_turma.get().strip() or None
        turma_padrao = self.var_turma.get().strip() or ""

        inicio_txt = getattr(self, "var_inicio").get().strip()
        fim_txt = getattr(self, "var_fim").get().strip()
        inicio = parse_user_date(inicio_txt) if inicio_txt else None
        fim = parse_user_date(fim_txt) if fim_txt else None
        if inicio_txt and inicio is None:
            messagebox.showerror("Erro", "Data Início inválida. Use dd/mm/aa ou dd/mm/aaaa.")
            return
        if fim_txt and fim is None:
            messagebox.showerror("Erro", "Data Fim inválida. Use dd/mm/aa ou dd/mm/aaaa.")
            return
        if inicio and fim and inicio > fim:
            messagebox.showerror("Erro", "Data Início não pode ser maior que Data Fim.")
            return

        saida_xlsx = self.var_saida_xlsx.get().strip()
        
        # Se o campo de saída estiver vazio, usa a pasta de entrada como padrão
        if not saida_xlsx:
            saida_xlsx = "relatorios_faltas_v5.xlsx"
            
        # Se o caminho não é absoluto, usa a pasta de entrada ou a pasta armazenada
        if not os.path.isabs(saida_xlsx):
            pasta_saida = self._pasta_saida if hasattr(self, '_pasta_saida') and self._pasta_saida else pasta
            saida_xlsx = os.path.join(pasta_saida, saida_xlsx)

        self._set_running_ui(True)
        worker = threading.Thread(
            target=self._run_worker,
            args=(pasta, limiar, regex_data, lista, turma_padrao, regex_turma, inicio, fim, saida_xlsx),
            daemon=True
        )
        worker.start()

def main():
    app = AppGUI()
    app.mainloop()

if __name__ == "__main__":
    main()

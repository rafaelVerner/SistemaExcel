import pandas as pd
from openpyxl import load_workbook
import os
import shutil
import json

class ExcelManager:
    def __init__(self):
        self.df = None
        self.file_path = None

    def load_excel(self, file_path):
        try:
            self.df = pd.read_excel(file_path, engine='openpyxl',dtype=str ).reset_index(drop=True)
            self.df = self.df.fillna(" ")
            self.file_path = file_path
            return True
        except Exception as e:
            print(f"Erro ao carregar arquivo Excel: {e}")
            return False
    
    def add_data(self, data):
        new_df = pd.DataFrame([data])
        if self.df is not None:
            if set(self.df.columns.tolist()) != set(new_df.columns.tolist()):
                print("Erro: As colunas do novo dado não correspondem às colunas existentes.")
                return False
            else:
                self.df = pd.concat([self.df, new_df], ignore_index=True)
                return True
        else:
            return False

    def save_excel(self):
        if self.df is not None:
            try:
                workbook = load_workbook(self.file_path)
                
                sheet = workbook.active
                if sheet.max_row > 1:
                    sheet.delete_rows(2, sheet.max_row - 1)
                    
                for row_idx, row in enumerate(self.df.values, start=2):
                    for col_idx, value in enumerate(row, start=1):
                        sheet.cell(row=row_idx, column=col_idx , value=value)
                        
                workbook.save(self.file_path)
                workbook.close()
                return True
            except Exception as e:
                print(f"Erro ao salvar arquivo Excel: {e}")
                return False
        else:
            
            return False

    def delete_data(self, index):
        if self.df is not None:
            try:
                self.df = self.df.drop(index)
                return True
            except Exception as e:
                print(f"Erro ao deletar dados: {e}")    
                return False
        else:
            return False

    def update_data(self, index, data):
        if self.df is not None:
            try:
                for key, value in data.items():
                    self.df.loc[index, key] = value
                return True
            except Exception as e:
                print(f"Erro ao atualizar dados: {e}")
                return False
        else:
            return False


    @staticmethod
    def _mapear_dia_para_numero(dia_str):
        """Converte nome do dia da semana para número (Segunda=1 ... Sábado=6)."""
        mapa = {
            "Segunda": 1,
            "Terça": 2,
            "Quarta": 3,
            "Quinta": 4,
            "Sexta": 5,
            "Sábado": 6,
        }
        return mapa.get(str(dia_str).strip(), 99)

    @staticmethod
    def _extrair_dia_hora(texto_dia_hora):
        """
        Extrai (numero_dia, hora_inicio) de uma string no formato
        'HH:MM-HH:MM/Dia' (ex: '08:00-10:00/Segunda').

        Retorna tupla (int, str) ou (99, '') quando não conseguir extrair.
        """
        try:
            texto = str(texto_dia_hora).strip()
            if "/" not in texto:
                return 99, ""
            parte_hora, parte_dia = texto.rsplit("/", 1)
            hora_inicio = parte_hora.split("-")[0].strip() if "-" in parte_hora else ""
            dia_numero = ExcelManager._mapear_dia_para_numero(parte_dia)
            return dia_numero, hora_inicio
        except Exception:
            return 99, ""

    def sort_data(self, columns, ascending=True):
        """Ordena o DataFrame pelas colunas informadas.

        Se alguma coluna contiver valores no formato combinado
        'HH:MM-HH:MM/Dia' (ex: '08:00-10:00/Segunda'), a ordenação
        prioriza o Dia primeiro e a Hora segundo, extraindo esses
        valores automaticamente.

        A ordenação é feita de forma natural (numeros como numeros,
        entao o 10 vem depois do 2) e ignorando maiusculas/minusculas
        em textos (nao ha prioridade de letras maiusculas).

        Args:
            columns: lista com os nomes das colunas para ordenar.
            ascending: se True, ordem crescente; se False, decrescente.

        Returns:
            True se ordenou com sucesso, False caso contrario
            (ex.: coluna nao encontrada ou DataFrame vazio).
        """
        if self.df is None or self.df.empty:
            return False

        missing = [c for c in columns if c not in self.df.columns]
        if missing:
            print(f"Erro: Colunas nao encontradas para ordenacao: {missing}")
            return False

        try:
            # Detecta se alguma coluna de ordenacao eh do tipo combinado 'HH:MM-HH:MM/Dia'
            coluna_combinada = None
            for col in columns:
                amostra = self.df[col].dropna().astype(str).head(5)
                if any("/" in v and any(d in v for d in ("Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado")) for v in amostra):
                    coluna_combinada = col
                    break

            if coluna_combinada:
                # Extrai dia (numero) e hora_inicio separadamente
                df_temp = self.df.copy()
                df_temp["__dia_num"] = df_temp[coluna_combinada].apply(
                    lambda v: ExcelManager._extrair_dia_hora(v)[0]
                )
                df_temp["__hora_ini"] = df_temp[coluna_combinada].apply(
                    lambda v: ExcelManager._extrair_dia_hora(v)[1]
                )

                cols_ordenacao = ["__dia_num", "__hora_ini"]
                df_temp = df_temp.sort_values(by=cols_ordenacao, ascending=[ascending, ascending])
                df_temp = df_temp.drop(columns=["__dia_num", "__hora_ini"])
                self.df = df_temp.reset_index(drop=True)
            else:
                # Ordenacao natural (numeros como numeros) e case-insensitive
                df_temp = self.df.copy()
                asc_list = [ascending] * len(columns) if isinstance(ascending, bool) else list(ascending)

                for col in columns:
                    serie = df_temp[col]
                    # Tenta converter para numerico; se todas as linhas forem numericas, ordena como numero
                    numerico = pd.to_numeric(serie, errors='coerce')
                    if numerico.notna().all():
                        df_temp["__sort_key_" + col] = numerico
                    else:
                        # Texto: ordena ignorando maiusculas/minusculas
                        df_temp["__sort_key_" + col] = serie.astype(str).str.lower()

                sort_cols = ["__sort_key_" + col for col in columns]
                df_temp = df_temp.sort_values(by=sort_cols, ascending=asc_list)
                df_temp = df_temp.drop(columns=sort_cols)
                self.df = df_temp.reset_index(drop=True)

            return True
        except Exception as e:
            print(f"Erro ao ordenar dados: {e}")
            return False

    def get_columns(self):
        return self.df.columns.tolist()
    
    def save_backup(self):
        if not self.file_path:
            return False
        
        backup_dir = "backups"
        
        if not os.path.exists(backup_dir):
            os.makedirs(backup_dir)
            
        base_name = os.path.basename(self.file_path)
        name_without_ext, ext = os.path.splitext(base_name)
        backup_name = f"{name_without_ext}_backup{ext}"
        backup_path = os.path.join(backup_dir, backup_name)
        try:
            shutil.copy2(self.file_path, backup_path)
            return True
        except Exception as e:
            print(f"Erro ao criar backup: {e}")
            return False

    # =====================================================================
    # Métodos para gerenciamento de abas dinâmicas (JSON)
    # =====================================================================
    @staticmethod
    def salvar_config_abas(abas, arquivo_json="config_abas.json"):
        """
        Salva a lista de abas em um arquivo JSON.

        Args:
            abas: lista de dicionários com 'nome' e 'arquivo'
            arquivo_json: caminho do arquivo JSON (padrão: config_abas.json)
        """
        try:
            dados = {"abas": abas}
            with open(arquivo_json, "w", encoding="utf-8") as f:
                json.dump(dados, f, ensure_ascii=False, indent=4)
            return True
        except Exception as e:
            print(f"Erro ao salvar configuração de abas: {e}")
            return False

    @staticmethod
    def carregar_config_abas(arquivo_json="config_abas.json"):
        """
        Carrega a lista de abas de um arquivo JSON.

        Returns:
            lista de dicionários com 'nome' e 'arquivo', ou lista vazia se não encontrar
        """
        try:
            if not os.path.exists(arquivo_json):
                return []
            with open(arquivo_json, "r", encoding="utf-8") as f:
                dados = json.load(f)
            return dados.get("abas", [])
        except Exception as e:
            print(f"Erro ao carregar configuração de abas: {e}")
            return []

    @staticmethod
    def criar_arquivo_exemplo(caminho):
        """
        Cria um arquivo Excel vazio com uma linha de cabeçalho exemplo,
        caso o arquivo não exista.
        """
        try:
            if not os.path.exists(caminho):
                df_vazio = pd.DataFrame(columns=["id", "nome", "valor"])
                df_vazio.to_excel(caminho, index=False, engine="openpyxl")
            return True
        except Exception as e:
            print(f"Erro ao criar arquivo exemplo: {e}")
            return False


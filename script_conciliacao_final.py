"""Ferramenta de conciliacao PIX (Itau x Razao)."""

from __future__ import annotations

import argparse
import re
import sys
import unicodedata
import shutil
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd


@dataclass
class PlanilhaConfig:
    """Configura os parametros de leitura de uma planilha Excel."""

    origem: Path
    sheet_name: str | None = None
    sheet_candidates: tuple[str, ...] = ()
    header: int = 0
    promote_first_row: bool = False

    def __post_init__(self) -> None:
        """Garante tipos consistentes e normaliza o caminho de origem."""
        self.origem = Path(self.origem)
        if not isinstance(self.sheet_candidates, tuple):
            self.sheet_candidates = tuple(self.sheet_candidates)


class ConciliadorPIX:
    """Orquestra o processo de conciliacao entre extrato Itau e razao contabil."""
    LIMITE_LINHAS_EXCEL = 1_048_576

    def __init__(
        self,
        extrato_config: PlanilhaConfig,
        razao_config: PlanilhaConfig,
        pasta_saida: Path | str = Path("resultados_conciliacao"),
    ) -> None:
        """Prepara o conciliador com as configuracoes de entrada e saida."""
        self.extrato_cfg = extrato_config
        self.razao_cfg = razao_config
        self.pasta_saida = Path(pasta_saida)
        self.base_dir = (
            Path(sys.executable).resolve().parent
            if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent
        )
        self.extrato: pd.DataFrame | None = None
        self.razao: pd.DataFrame | None = None
        self.extrato_original: pd.DataFrame | None = None
        self.razao_original: pd.DataFrame | None = None
        self.resultado: dict[str, object] | None = None

    @staticmethod
    def _slugify(value: str) -> str:
        """Converte um texto em identificador minusculo seguro para uso como coluna."""
        normal = unicodedata.normalize("NFKD", str(value))
        ascii_only = ''.join(ch for ch in normal if not unicodedata.combining(ch))
        slug = re.sub(r"[^0-9A-Za-z]+", "_", ascii_only).strip("_").lower()
        return slug or "col"

    @staticmethod
    def _standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
        """Normaliza nomes de colunas removendo acentos e duplicidades."""
        cleaned: list[str] = []
        seen: dict[str, int] = {}
        for col in df.columns:
            base = ConciliadorPIX._slugify(col)
            count = seen.get(base, 0)
            cleaned.append(f"{base}_{count}" if count else base)
            seen[base] = count + 1
        df.columns = cleaned
        return df

    @staticmethod
    def _add_row_id(df: pd.DataFrame) -> pd.DataFrame:
        """Cria coluna identificadora que facilita rastrear linhas apos merges."""
        df = df.reset_index(drop=True)
        df["_row_id"] = df.index.astype("int64")
        return df.set_index("_row_id", drop=False)

    @staticmethod
    def _enrich_extrato_tokens(df: pd.DataFrame) -> pd.DataFrame:
        """Gera tokens derivados de campos do extrato para ajudar no pareamento."""
        def tail_alpha(value: str) -> str:
            if not isinstance(value, str):
                return ""
            match = re.search(r"([A-Za-z][A-Za-z0-9]{5,})$", value)
            return match.group(1).lower() if match else ""

        def tail_numeric(value: str) -> str:
            if not isinstance(value, str):
                return ""
            match = re.search(r"(\d{6,})$", value)
            return match.group(1) if match else ""

        def qr_short(value: str) -> str:
            if not isinstance(value, str):
                return ""
            clean = re.sub(r"[^0-9A-Za-z]", "", value).lower()
            return clean[-6:] if len(clean) >= 6 else clean

        id_series = df.get('id_pagamento', pd.Series('', index=df.index, dtype=object)).astype(str)
        df['token_alpha'] = id_series.apply(tail_alpha)
        df['token_alpha_short'] = df['token_alpha'].apply(lambda x: x[-6:] if len(x) >= 6 else x)
        df['token_numeric'] = id_series.apply(tail_numeric)
        df['token_combo'] = [f"{num}_{alpha}" if num and alpha else '' for num, alpha in zip(df['token_numeric'], df['token_alpha_short'])]
        qr_series = df.get('id_qr_code', pd.Series('', index=df.index, dtype=object)).astype(str)
        df['token_qr_short'] = qr_series.apply(qr_short)
        return df

    @staticmethod
    def _enrich_razao_tokens(df: pd.DataFrame) -> pd.DataFrame:
        """Extrai tokens relevantes do texto da razao para conciliar com o extrato."""
        def extract_tokens(texto: str) -> tuple[str, str, str, str]:
            tokens = [re.sub(r"[^0-9A-Za-z]", '', t) for t in str(texto).split() if t]
            tokens = [t for t in tokens if t]
            token_alpha = ''
            token_numeric = ''
            for token in reversed(tokens):
                if not token_alpha and any(c.isalpha() for c in token) and len(token) >= 5:
                    token_alpha = token.lower()
                elif not token_numeric and token.isdigit() and len(token) >= 6:
                    token_numeric = token
                if token_alpha and token_numeric:
                    break
            if not token_alpha:
                for token in reversed(tokens):
                    if len(token) >= 6 and token.lower() != 'ptpx':
                        token_alpha = token.lower()
                        break
            if token_alpha == '0':
                token_alpha = ''
            token_alpha_short = token_alpha[-6:] if len(token_alpha) >= 6 else token_alpha
            token_combo = f"{token_numeric}_{token_alpha_short}" if token_numeric and token_alpha_short else ''
            return token_alpha, token_alpha_short, token_numeric, token_combo

        mapped = df.get('texto', pd.Series('', index=df.index, dtype=object)).apply(extract_tokens)
        df['token_alpha'] = mapped.apply(lambda x: x[0])
        df['token_alpha_short'] = mapped.apply(lambda x: x[1])
        df['token_numeric'] = mapped.apply(lambda x: x[2])
        df['token_combo'] = mapped.apply(lambda x: x[3])
        return df

    @staticmethod
    def _normalize_sheet_key(name: str) -> str:
        """Remove acentos e espacos para comparar nomes de abas."""
        normal = unicodedata.normalize("NFKD", str(name))
        ascii_only = ''.join(ch for ch in normal if not unicodedata.combining(ch))
        return re.sub(r"\s+", "", ascii_only).lower()

    @classmethod
    def _find_path_by_slug(cls, path: Path) -> Path | None:
        """Procura arquivo equivalente usando slug quando o nome exato nao existe."""
        parent = path.parent if path.parent != Path('') else Path('.')
        if not parent.exists():
            return None
        target_slug = cls._slugify(path.name)
        for candidate in parent.iterdir():
            if cls._slugify(candidate.name) == target_slug:
                return candidate
        return None

    def _resolve_input_path(self, config: PlanilhaConfig) -> Path:
        """Resolve o caminho real do arquivo a partir da configuracao fornecida."""
        origem_config = config.origem
        candidatos: list[Path] = []

        if origem_config.is_absolute():
            candidatos.append(origem_config)
        else:
            candidatos.append(Path.cwd() / origem_config)
            candidatos.append(self.base_dir / origem_config)

        for candidato in candidatos:
            candidato = candidato.resolve()
            if candidato.exists():
                break
            substituto = self._find_path_by_slug(candidato)
            if substituto is not None and substituto.exists():
                candidato = substituto
                break
        else:
            raise FileNotFoundError(f"Arquivo ou pasta nao encontrado: '{origem_config}'.")

        if candidato.is_file():
            return candidato

        if candidato.is_dir():
            arquivos = sorted(
                (p for p in candidato.glob("*.xlsx") if p.is_file() and not p.name.startswith("~$")),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
            if arquivos:
                selecionado = arquivos[0]
                print(f"  Usando arquivo mais recente em '{candidato}': {selecionado.name}")
                return selecionado

        raise FileNotFoundError(f"Arquivo ou pasta nao encontrado: '{origem_config}'.")

    def _select_sheet_name(
        self,
        workbook: pd.ExcelFile,
        preferred: str | None,
        candidates: tuple[str, ...],
    ) -> str:
        """Seleciona a aba mais adequada conforme preferencias e candidatos."""
        sheet_names = workbook.sheet_names
        if not sheet_names:
            raise ValueError("Nenhuma aba encontrada no arquivo Excel.")
        lookup = {self._normalize_sheet_key(nome): nome for nome in sheet_names}
        options: list[str | None] = []
        if preferred:
            options.append(preferred)
        options.extend(candidates)
        for option in options:
            if not option:
                continue
            key = self._normalize_sheet_key(option)
            if key in lookup:
                return lookup[key]
            matches = [nome for nome in sheet_names if key in self._normalize_sheet_key(nome)]
            if matches:
                return matches[0]
        if preferred:
            print(
                f"  Aviso: aba '{preferred}' nao encontrada. Usando primeira aba '{sheet_names[0]}'."
            )
        return sheet_names[0]

    def _ler_planilha(self, config: PlanilhaConfig) -> tuple[pd.DataFrame, Path, str]:
        """Abre uma planilha Excel aplicando cabecalho e promocao de primeira linha."""
        caminho = self._resolve_input_path(config)
        with pd.ExcelFile(caminho, engine="openpyxl") as workbook:
            aba = self._select_sheet_name(workbook, config.sheet_name, config.sheet_candidates)
            df = pd.read_excel(workbook, sheet_name=aba, header=config.header)
        if config.promote_first_row and not df.empty:
            cabecalho = df.iloc[0].tolist()
            df = df.iloc[1:].copy()
            df.columns = cabecalho
        return df, caminho, aba

    def carregar_extrato_itau(self) -> pd.DataFrame:
        """Le, padroniza e enriquece o DataFrame originado do extrato Itau."""
        print("Carregando extrato Itau...")
        df, caminho, aba = self._ler_planilha(self.extrato_cfg)
        print(f"  Arquivo: {caminho}")
        print(f"  Aba: {aba}")
        if df.empty:
            print("  Aviso: extrato vazio apos leitura.")
            self.extrato = df
            self.extrato_original = df.copy()
            return df

        # Armazenar cÃ³pia original ANTES de processar (com nomes de coluna originais)
        self.extrato_original = df.copy()

        df = self._standardize_columns(df)

        colunas = {
            'identificador_pagamento': 'id_pagamento',
            'valor_recebido': 'valor',
            'tipo_tarifa': 'tipo_tarifa',
            'tarifa': 'tarifa',
            'juros': 'juros',
            'multa': 'multa',
            'desconto': 'desconto',
            'abatimento': 'abatimento',
            'data_do_pagamento': 'data_pagamento',
            'hora_do_pagamento': 'hora_pagamento',
            'data_contabil': 'data_contabil',
            'cpf_cnpj_do_pagador_efetivo': 'cpf_cnpj_pagador',
            'nome_do_pagador_efetivo': 'nome_pagador',
            'valor_devolvido': 'valor_devolvido',
            'valor_restante': 'valor_restante',
            'tem_devolucao': 'tem_devolucao',
            'chave_pix': 'chave_pix',
            'identificador_do_qr_code': 'id_qr_code',
            'tipo_de_qr_code': 'tipo_qr_code',
            'data_da_emissao': 'data_emissao',
            'hora_da_emissao': 'hora_emissao',
            'data_de_vencimento_expiracao': 'data_vencimento',
            'hora_de_vencimento_expiracao': 'hora_vencimento',
            'cpf_cnpj_do_pagador_cadastrado': 'cpf_cnpj_cadastrado',
            'nome_do_pagador_cadastrado': 'nome_cadastrado',
        }
        df = df.rename(columns=colunas)

        required = {"valor", "data_pagamento"}
        missing = [col for col in required if col not in df.columns]
        if missing:
            raise ValueError(
                f"Colunas obrigatorias ausentes no extrato: {', '.join(missing)}"
            )

        df["data_pagamento"] = pd.to_datetime(
            df["data_pagamento"], format="%d/%m/%Y", errors="coerce"
        )
        df["valor"] = pd.to_numeric(df["valor"], errors="coerce")
        df = df.dropna(subset=["valor", "data_pagamento"])

        df["cpf_cnpj_pagador_limpo"] = (
            df.get("cpf_cnpj_pagador", pd.Series("", index=df.index, dtype=object))
            .astype(str)
            .str.replace(r"[^0-9]", "", regex=True)
        )
        df["cpf_cnpj_cadastrado_limpo"] = (
            df.get("cpf_cnpj_cadastrado", pd.Series("", index=df.index, dtype=object))
            .astype(str)
            .str.replace(r"[^0-9]", "", regex=True)
        )

        # Excluir registros com devoluÃ§Ã£o (coluna "tem_devolucao" = "sim")
        if "tem_devolucao" in df.columns:
            registros_antes_devol = len(df)
            df = df[df["tem_devolucao"].astype(str).str.lower().str.strip() != "sim"]
            devolvidos = registros_antes_devol - len(df)
            if devolvidos > 0:
                print(f"  Registros com devoluÃ§Ã£o excluÃ­dos: {devolvidos:,}")

        df = self._enrich_extrato_tokens(df)
        df = self._add_row_id(df)
        self.extrato = df

        print(f"Extrato carregado: {len(df):,} registros validos")
        if not df.empty:
            print(f"  Periodo: {df['data_pagamento'].min()} a {df['data_pagamento'].max()}")
            print(f"  Valor total: R$ {df['valor'].sum():,.2f}")
        return df

    def carregar_razao(self) -> pd.DataFrame:
        """Le, filtra e enriquece a razao contabil vinda do ERP."""
        print("Carregando razao...")
        df, caminho, aba = self._ler_planilha(self.razao_cfg)
        print(f"  Arquivo: {caminho}")
        print(f"  Aba: {aba}")
        if df.empty:
            print("  Aviso: razao vazia apos leitura.")
            self.razao = df
            self.razao_original = df.copy()
            return df

        # Armazenar cÃ³pia original ANTES de processar (com nomes de coluna originais)
        self.razao_original = df.copy()

        df = self._standardize_columns(df)

        colunas = {
            'tp_doc': 'tipo_doc',
            'div': 'div',
            'data_doc': 'data_doc',
            'dt_lcto': 'data_lancamento',
            'no_doc': 'numero_doc',
            'cl': 'cl',
            'mont_em_mi': 'valor',
            'moedi': 'moeda',
            'texto': 'texto',
            'chvrefer_cabec_1': 'chave_referencia',
            'entrado_em': 'entrado_em',
            'estorno_c': 'estorno',
        }
        df = df.rename(columns=colunas)

        required = {"valor", "data_doc", "texto"}
        missing = [col for col in required if col not in df.columns]
        if missing:
            raise ValueError(
                f"Colunas obrigatorias ausentes na razao: {', '.join(missing)}"
            )

        df["data_doc"] = pd.to_datetime(df["data_doc"], format="%d.%m.%Y", errors="coerce")
        df["data_lancamento"] = pd.to_datetime(
            df.get("data_lancamento"), format="%d.%m.%Y", errors="coerce"
        )
        df["entrado_em"] = pd.to_datetime(
            df.get("entrado_em"), format="%d.%m.%Y", errors="coerce"
        )
        df["valor"] = pd.to_numeric(df["valor"], errors="coerce")

        # Excluir apenas estornos (linhas com valor na coluna "estorno")
        registros_antes_estorno = len(df)
        df = df[df["estorno"].isna() | (df["estorno"].astype(str).str.strip() == '')]
        estornados = registros_antes_estorno - len(df)
        if estornados > 0:
            print(f"  Registros estornados excluÃ­dos: {estornados:,}")
        df = df.dropna(subset=["valor", "data_doc"])

        df = self._enrich_razao_tokens(df)
        df = self._add_row_id(df)
        self.razao = df

        print(f"Razao carregada: {len(df):,} registros validos")
        if not df.empty:
            print(f"  Periodo: {df['data_doc'].min()} a {df['data_doc'].max()}")
            print(f"  Valor total: R$ {df['valor'].sum():,.2f}")
        return df

    def _extrair_identificadores_razao(self, df: pd.DataFrame) -> pd.DataFrame:
        """Captura identificadores do tipo 'E...' presentes nos textos da razao."""
        padrao = re.compile(r"E[A-Za-z0-9]+", re.IGNORECASE)
        trabalho = df.copy()
        trabalho["_base_row_id"] = trabalho["_row_id"]
        trabalho["_ids_extraidos"] = (
            trabalho.get("texto", pd.Series("", index=trabalho.index, dtype=object))
            .astype(str)
            .apply(padrao.findall)
        )
        expandido = trabalho.explode("_ids_extraidos")
        expandido = expandido.dropna(subset=["_ids_extraidos"]).reset_index(drop=True)
        if expandido.empty:
            return expandido
        expandido = expandido.rename(columns={"_ids_extraidos": "id_pagamento"})
        expandido["id_pagamento"] = expandido["id_pagamento"].apply(self._normalizar_id_pagamento)
        expandido = expandido[expandido["id_pagamento"].str.len() > 1].copy()
        if expandido.empty:
            return expandido
        expandido = expandido.drop_duplicates(subset=["_base_row_id", "id_pagamento"])
        expandido["_pair_id"] = expandido.index.astype("int64")
        return expandido

    @staticmethod
    def _normalizar_id_pagamento(value: object) -> str:
        """Normaliza ID para comparacao exata: apenas alfanumerico e em maiusculas."""
        valor = re.sub(r"[^0-9A-Za-z]", "", str(value)).upper()
        return valor if valor.startswith("E") and len(valor) > 1 else ""

    @staticmethod
    def _extrair_ultimos_6_caracteres_identificador(value: str) -> str:
        """Extrai os 6 ultimos caracteres alfanumericos de um identificador 'E...'."""
        alfanumerico = re.sub(r"[^0-9A-Za-z]", "", str(value))
        return alfanumerico[-6:].lower() if len(alfanumerico) >= 6 else ""

    @staticmethod
    def _selecionar_pares_unicos(
        pares: pd.DataFrame,
        coluna_itau: str = "row_id_itau",
        coluna_razao: str = "_base_row_id",
    ) -> pd.DataFrame:
        """Garante pareamento 1x1: cada linha de Itau e razao so pode ser usada uma vez."""
        if pares.empty:
            return pares
        pares = pares.sort_values([coluna_itau, coluna_razao], kind="stable")
        pares = pares.drop_duplicates(subset=[coluna_itau], keep="first")
        pares = pares.sort_values([coluna_razao, coluna_itau], kind="stable")
        pares = pares.drop_duplicates(subset=[coluna_razao], keep="first")
        return pares.sort_values([coluna_itau, coluna_razao], kind="stable").reset_index(drop=True)

    def _combine_pairs(self, itau_rows: pd.DataFrame, razao_rows: pd.DataFrame) -> pd.DataFrame:
        """Unifica os registros conciliados de Itau e razao em um unico DataFrame."""
        itau = itau_rows.reset_index(drop=True).rename(
            columns=lambda c: "row_id_itau" if c == "_row_id" else f"{c}_itau"
        )
        razao = razao_rows.reset_index(drop=True).rename(
            columns=lambda c: "row_id_razao" if c == "_row_id" else f"{c}_razao"
        )
        return pd.concat([itau, razao], axis=1)

    def _parear_por_token(
        self,
        extrato: pd.DataFrame,
        razao: pd.DataFrame,
        token_col: str,
        descricao: str,
    ) -> tuple[pd.DataFrame, set[int], set[int]]:
        """Tenta conciliar usando uma coluna de token especifica compartilhada."""
        if token_col not in extrato.columns or token_col not in razao.columns:
            return pd.DataFrame(), set(), set()

        e = extrato[["chave_conciliacao", "_row_id", token_col]].copy()
        r = razao[["chave_conciliacao", "_row_id", token_col]].copy()

        e = e[e[token_col].astype(str).str.len() > 0]
        r = r[r[token_col].astype(str).str.len() > 0]

        if e.empty or r.empty:
            return pd.DataFrame(), set(), set()

        e = e.rename(columns={"_row_id": "_row_id_itau"})
        r = r.rename(columns={"_row_id": "_row_id_razao"})

        pares = e.merge(
            r,
            on=["chave_conciliacao", token_col],
            how="inner",
        )

        if pares.empty:
            return pd.DataFrame(), set(), set()

        pares = pares.sort_values(["_row_id_itau", "_row_id_razao"])
        pares = pares.drop_duplicates(subset=["_row_id_itau"])
        pares = pares.sort_values(["_row_id_razao", "_row_id_itau"])
        pares = pares.drop_duplicates(subset=["_row_id_razao"])

        if pares.empty:
            return pd.DataFrame(), set(), set()

        print(f"  Conciliacao por token ({descricao}): {len(pares):,} pares")
        resultado = pares[["chave_conciliacao", "_row_id_itau", "_row_id_razao"]].copy()
        return resultado, set(resultado["_row_id_itau"]), set(resultado["_row_id_razao"])

    def _conciliar_por_identificador(self) -> tuple[pd.DataFrame, set[int], set[int]]:
        """Etapa inicial: usa identificadores explicitos do Itau para conciliar."""
        print("\nEtapa 1: conciliacao por identificador (ID completo)")
        if self.extrato is None or self.razao is None:
            return pd.DataFrame(), set(), set()

        if "id_pagamento" not in self.extrato.columns:
            print("  Extrato sem coluna 'id_pagamento'. Pulando etapa.")
            return pd.DataFrame(), set(), set()

        razao_expandida = self._extrair_identificadores_razao(self.razao)
        if razao_expandida.empty:
            print("  Nenhum identificador encontrado na razao.")
            return pd.DataFrame(), set(), set()

        extrato_ids = self.extrato[["id_pagamento", "_row_id"]].copy()
        extrato_ids["id_pagamento"] = extrato_ids["id_pagamento"].apply(self._normalizar_id_pagamento)
        extrato_ids = extrato_ids[extrato_ids["id_pagamento"].str.len() > 1].copy()
        extrato_ids = extrato_ids.rename(columns={"_row_id": "row_id_itau"})

        razao_ids = razao_expandida[["id_pagamento", "_base_row_id"]].copy()

        if extrato_ids.empty or razao_ids.empty:
            print("  Nenhum ID valido encontrado para conciliacao.")
            return pd.DataFrame(), set(), set()

        pares_id = extrato_ids.merge(razao_ids, on=["id_pagamento"], how="inner")
        pares_id = self._selecionar_pares_unicos(pares_id)

        conciliados_partes: list[pd.DataFrame] = []
        itau_conciliados: set[int] = set()
        razao_conciliados: set[int] = set()

        if not pares_id.empty:
            itau_rows = self.extrato.loc[pares_id["row_id_itau"]].copy()
            razao_rows = self.razao.loc[pares_id["_base_row_id"]].copy()
            conciliados_id = self._combine_pairs(itau_rows, razao_rows)
            conciliados_id["tipo_conciliacao"] = "Por ID completo"
            conciliados_partes.append(conciliados_id)
            itau_conciliados.update(pares_id["row_id_itau"])
            razao_conciliados.update(pares_id["_base_row_id"])
            print(f"  Pareamentos por identificador completo: {len(conciliados_id):,}")

        if not conciliados_partes:
            print("  Nenhum pareamento por identificador encontrado.")
            return pd.DataFrame(), set(), set()

        conciliados = pd.concat(conciliados_partes, ignore_index=True, sort=False)

        print(f"  Encontrados {len(conciliados):,} pareamentos por identificador.")
        return conciliados, itau_conciliados, razao_conciliados

    def _conciliar_por_valor_data(
        self, extrato_df: pd.DataFrame, razao_df: pd.DataFrame
    ) -> tuple[pd.DataFrame, set[int], set[int]]:
        """Etapa complementar: DESABILITADA - CritÃ©rio por valor+data removido por inconsistÃªncia."""
        print("\nEtapa 2: conciliacao por valor + data")
        print("  DESABILITADA: critÃ©rio removido por ter muita inconsistÃªncia.")
        return pd.DataFrame(), set(), set()

    def _verificar_integridade(
        self,
        nao_conc_itau: pd.DataFrame,
        nao_conc_razao: pd.DataFrame,
        total_conc: int,
    ) -> dict[str, object]:
        """Valida se a soma de conciliados e nao conciliados bate com os totais lidos."""
        total_itau = len(self.extrato) if self.extrato is not None else 0
        total_razao = len(self.razao) if self.razao is not None else 0
        total_nao_itau = len(nao_conc_itau)
        total_nao_razao = len(nao_conc_razao)

        soma_itau = total_conc + total_nao_itau
        soma_razao = total_conc + total_nao_razao

        integridade_itau = soma_itau == total_itau
        integridade_razao = soma_razao == total_razao

        relatorio = {
            "data_verificacao": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "total_itau_original": total_itau,
            "total_razao_original": total_razao,
            "total_conciliados": total_conc,
            "total_nao_conciliados_itau": total_nao_itau,
            "total_nao_conciliados_razao": total_nao_razao,
            "soma_itau": soma_itau,
            "soma_razao": soma_razao,
            "integridade_itau": integridade_itau,
            "integridade_razao": integridade_razao,
            "diferenca_itau": total_itau - soma_itau,
            "diferenca_razao": total_razao - soma_razao,
            "status_geral": "PERFEITO" if integridade_itau and integridade_razao else "PROBLEMAS DETECTADOS",
        }

        print("\nVerificacao de integridade:")
        print(f"  Itau: conciliados + nao conciliados = {soma_itau:,} (esperado {total_itau:,})")
        print(f"  Razao: conciliados + nao conciliados = {soma_razao:,} (esperado {total_razao:,})")
        if relatorio["status_geral"] == "PERFEITO":
            print("  Resultado: integridade perfeita.")
        else:
            print("  Resultado: inconsistencias detectadas.")
        return relatorio

    def conciliar_dados(self) -> dict[str, object]:
        """Executa o pipeline completo de conciliacao e retorna estrutura consolidada."""
        if self.extrato is None or self.razao is None:
            raise RuntimeError("Carregue os dados antes de conciliar.")

        print("\nIniciando conciliacao...")
        conc_id, itau_id_set, razao_id_set = self._conciliar_por_identificador()

        extrato_restante = self.extrato[~self.extrato.index.isin(itau_id_set)]
        razao_restante = self.razao[~self.razao.index.isin(razao_id_set)]

        conc_valor, itau_valor_set, razao_valor_set = self._conciliar_por_valor_data(
            extrato_restante, razao_restante
        )

        itau_conciliados = itau_id_set | itau_valor_set
        razao_conciliados = razao_id_set | razao_valor_set

        nao_conc_itau = self.extrato[~self.extrato.index.isin(itau_conciliados)].copy()
        nao_conc_razao = self.razao[~self.razao.index.isin(razao_conciliados)].copy()

        conciliados_total = pd.concat([conc_id, conc_valor], ignore_index=True, sort=False)

        resumo = {
            "total_itau": len(self.extrato),
            "total_razao": len(self.razao),
            "total_conciliados": len(conciliados_total),
            "conciliados_por_id": len(conc_id),
            "conciliados_por_valor_data": len(conc_valor),
            "nao_conciliados_itau": len(nao_conc_itau),
            "nao_conciliados_razao": len(nao_conc_razao),
            "valor_conciliado": conciliados_total.get("valor_itau", pd.Series(dtype=float)).sum(),
            "valor_conciliado_por_id": conc_id.get("valor_itau", pd.Series(dtype=float)).sum(),
            "valor_conciliado_por_valor_data": conc_valor.get("valor_itau", pd.Series(dtype=float)).sum(),
            "valor_nao_conciliado_itau": nao_conc_itau.get("valor", pd.Series(dtype=float)).sum(),
            "valor_nao_conciliado_razao": nao_conc_razao.get("valor", pd.Series(dtype=float)).sum(),
        }

        relatorio_integridade = self._verificar_integridade(
            nao_conc_itau, nao_conc_razao, len(conciliados_total)
        )

        self.resultado = {
            "conciliados": conciliados_total,
            "conciliados_por_id": conc_id,
            "conciliados_por_valor_data": conc_valor,
            "nao_conciliados_itau": nao_conc_itau,
            "nao_conciliados_razao": nao_conc_razao,
            "resumo": resumo,
            "relatorio_integridade": relatorio_integridade,
        }
        return self.resultado

    def salvar_resultados(self, pasta_saida: Path | None = None) -> None:
        """Exporta DataFrames resultantes em arquivos Excel ou CSV."""
        if self.resultado is None:
            print("Nenhum resultado para salvar.")
            return

        destino = Path(pasta_saida) if pasta_saida else self.pasta_saida
        if destino.exists():
            self._limpar_pasta_saida(destino)
        destino.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        limite_excel = 1_048_576

        conciliados = self.resultado["conciliados"].copy()
        nao_conc_itau = self.resultado["nao_conciliados_itau"].copy()
        nao_conc_razao = self.resultado["nao_conciliados_razao"].copy()
        resumo = pd.DataFrame([self.resultado["resumo"]])
        relatorio = pd.DataFrame([self.resultado["relatorio_integridade"]])

        print("\nSalvando resultados...")

        if len(conciliados) <= limite_excel:
            caminho_conc = destino / f"conciliados_{timestamp}.xlsx"
            conciliados.to_excel(caminho_conc, index=False)
        else:
            caminho_conc = destino / f"conciliados_{timestamp}.csv"
            conciliados.to_csv(caminho_conc, index=False, encoding="utf-8-sig")
        print(f"  Conciliados: {caminho_conc}")

        if len(nao_conc_itau) <= limite_excel:
            caminho_itau = destino / f"nao_conciliados_itau_{timestamp}.xlsx"
            nao_conc_itau.to_excel(caminho_itau, index=False)
        else:
            caminho_itau = destino / f"nao_conciliados_itau_{timestamp}.csv"
            nao_conc_itau.to_csv(caminho_itau, index=False, encoding="utf-8-sig")
        print(f"  Nao conciliados Itau: {caminho_itau}")

        if len(nao_conc_razao) <= limite_excel:
            caminho_razao = destino / f"nao_conciliados_razao_{timestamp}.xlsx"
            nao_conc_razao.to_excel(caminho_razao, index=False)
        else:
            caminho_razao = destino / f"nao_conciliados_razao_{timestamp}.csv"
            nao_conc_razao.to_csv(caminho_razao, index=False, encoding="utf-8-sig")
        print(f"  Nao conciliados Razao: {caminho_razao}")

        caminho_resumo = destino / f"resumo_conciliacao_{timestamp}.xlsx"
        resumo.to_excel(caminho_resumo, index=False)
        print(f"  Resumo: {caminho_resumo}")

        caminho_relatorio = destino / f"relatorio_integridade_{timestamp}.xlsx"
        relatorio.to_excel(caminho_relatorio, index=False)
        print(f"  Relatorio de integridade: {caminho_relatorio}")

    def executar(self) -> None:
        """Fluxo completo: carrega, concilia e grava arquivos tratativos."""
        try:
            self.carregar_extrato_itau()
            self.carregar_razao()
            self.conciliar_dados()
            self.salvar_resultados()
            self.gerar_relatorio_detalhado()
            print("\nConciliacao concluida com sucesso.")
        except Exception as err:
            print(f"Erro durante a conciliacao: {err}")
        finally:
            self._pausar_se_executavel()

    def _limpar_pasta_saida(self, destino: Path) -> None:
        """Remove arquivos existentes na pasta de resultados antes de salvar novos."""
        for item in destino.iterdir():
            if item.is_file():
                item.unlink(missing_ok=True)
            elif item.is_dir():
                shutil.rmtree(item)

    def _carregar_dados_originais(self) -> tuple[pd.DataFrame, pd.DataFrame]:
        """Carrega dados originais (sem processamento) mantendo colunas originais."""
        print("\nCarregando dados originais para relatÃ³rio detalhado...")
        # Usar os dados jÃ¡ armazenados
        if self.extrato_original is not None and self.razao_original is not None:
            return self.extrato_original, self.razao_original
        # Fallback: carregar novamente
        extrato_orig, _, _ = self._ler_planilha(self.extrato_cfg)
        razao_orig, _, _ = self._ler_planilha(self.razao_cfg)
        print(f"  Extrato original: {len(extrato_orig):,} linhas")
        print(f"  Razao original: {len(razao_orig):,} linhas")
        return extrato_orig, razao_orig

    def gerar_relatorio_detalhado(self) -> None:
        """Gera relatorio detalhado com 5 abas e fallback seguro para CSV."""
        if self.resultado is None:
            print("Nenhum resultado para gerar relatorio detalhado.")
            return

        print("\nGerando relatorio detalhado...")
        extrato_orig, razao_orig = self._carregar_dados_originais()

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        relatorio_path = self.pasta_saida / f"relatorio_detalhado_{timestamp}.xlsx"
        if len(extrato_orig) > self.LIMITE_LINHAS_EXCEL or len(razao_orig) > self.LIMITE_LINHAS_EXCEL:
            extrato_csv = self.pasta_saida / f"relatorio_detalhado_extrato_{timestamp}.csv"
            razao_csv = self.pasta_saida / f"relatorio_detalhado_razao_{timestamp}.csv"
            extrato_orig.to_csv(extrato_csv, index=False, encoding="utf-8-sig")
            razao_orig.to_csv(razao_csv, index=False, encoding="utf-8-sig")

            aviso = pd.DataFrame(
                {
                    "mensagem": [
                        "Volume excede limite de linhas do Excel para relatorio detalhado.",
                        "Arquivos CSV completos foram gerados na pasta de saida.",
                    ],
                    "arquivo": [str(extrato_csv), str(razao_csv)],
                }
            )
            with pd.ExcelWriter(relatorio_path, engine="openpyxl") as writer:
                aviso.to_excel(writer, sheet_name="AVISO", index=False)
            print(f"  Relatorio detalhado: {relatorio_path}")
            print(f"  Extrato completo (CSV): {extrato_csv}")
            print(f"  Razao completa (CSV): {razao_csv}")
            return

        try:
            with pd.ExcelWriter(relatorio_path, engine="openpyxl") as writer:
                self._gerar_aba_extrato(extrato_orig, writer)
                self._gerar_aba_razao(razao_orig, writer)
                self._gerar_aba_estornos(razao_orig, writer)
                self._gerar_aba_devolutivos(extrato_orig, writer)
                self._gerar_aba_fora_periodo(extrato_orig, writer)
        except Exception:
            try:
                relatorio_path.unlink(missing_ok=True)
            except OSError:
                pass
            raise

        print(f"  Relatorio detalhado: {relatorio_path}")
    @staticmethod
    def _pausar_se_executavel() -> None:
        """Evita que a janela feche imediatamente quando rodar como executavel."""
        if getattr(sys, "frozen", False):
            try:
                input("\nPressione Enter para sair...")
            except EOFError:
                pass


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Define e interpreta os argumentos de linha de comando da ferramenta."""
    parser = argparse.ArgumentParser(
        description="Ferramenta de conciliacao PIX (Itau x Razao)."
    )
    parser.add_argument(
        "--extrato",
        type=Path,
        default=Path("extrato_itau"),
        help="Arquivo ou pasta do extrato do Itau (padrao: %(default)s).",
    )
    parser.add_argument(
        "--razao",
        type=Path,
        default=Path("razao"),
        help="Arquivo ou pasta da razao contabil (padrao: %(default)s).",
    )
    parser.add_argument(
        "--sheet-extrato",
        dest="sheet_extrato",
        help="Nome da aba do extrato (opcional).",
    )
    parser.add_argument(
        "--sheet-razao",
        dest="sheet_razao",
        help="Nome da aba da razao (opcional).",
    )
    parser.add_argument(
        "--saida",
        type=Path,
        default=Path("resultados_conciliacao"),
        help="Diretorio de saida para os relatorios (padrao: %(default)s).",
    )
    parser.add_argument(
        "--extrato-header",
        type=int,
        default=16,
        help="Indice (zero-based) da linha de cabecalho do extrato (padrao: %(default)s).",
    )
    parser.add_argument(
        "--razao-header",
        type=int,
        default=4,
        help="Indice (zero-based) da linha de cabecalho da razao (padrao: %(default)s).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    """Ponto de entrada do script para uso via CLI."""
    args = parse_args(argv)

    extrato_cfg = PlanilhaConfig(
        origem=args.extrato,
        sheet_name=args.sheet_extrato,
        sheet_candidates=(
            "qrcode_recebidos",
            "qrcode recebidos",
            "qrcode_recebidos_1",
            "qrcode_recebidos_2",
        ),
        header=args.extrato_header,
        promote_first_row=True,
    )

    razao_cfg = PlanilhaConfig(
        origem=args.razao,
        sheet_name=args.sheet_razao,
        sheet_candidates=(
            "razao pix ago25 .1",
            "razao pix ago25 .1",
            "razao pix ago25",
            "razao pix",
        ),
        header=args.razao_header,
        promote_first_row=True,
    )

    conciliador = ConciliadorPIX(extrato_cfg, razao_cfg, args.saida)
    conciliador.executar()


if __name__ == "__main__":
    main()

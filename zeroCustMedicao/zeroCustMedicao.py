# -*- coding: utf-8 -*-
"""
================================================================================
SISTEMA DE VALIDAÇÃO DE MEDIÇÕES DE TANQUES - REDE ESTORIL
Versão: 4.0 (Refatorada)
Arquitetura: Clean Architecture (Domain-Driven Design Simplificado)
Foco: Clareza Operacional e Robustez
================================================================================
"""

import os
import logging
import datetime
from dataclasses import dataclass
from enum import Enum
from typing import List, Dict, Optional, Any
from decimal import Decimal

# ===== VERIFICAÇÃO DE DEPENDÊNCIAS =====
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from filelock import FileLock, Timeout
except ImportError:
    print("\n" + "!" * 80)
    print("ERRO CRÍTICO: Bibliotecas necessárias não encontradas.")
    print("Por favor, execute no terminal: pip install openpyxl filelock")
    print("!" * 80 + "\n")
    exit(1)

# ===== CONFIGURAÇÃO DE LOGS =====
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("ValidacaoTanques")

# =============================================================================
# 1. CAMADA DE CONFIGURAÇÃO (Global)
# =============================================================================

class Config:
    """Parâmetros globais do sistema e constantes de negócio."""
    
    # Identificação
    NOME_POSTO = "REDE ESTORIL - BOA VISTA"
    CODIGO_POSTO = "BV-01"
    
    # Arquivos
    ARQUIVO_DADOS = "medicoes_tanques.xlsx"
    LOCK_FILE = "medicoes_tanques.xlsx.lock"
    ABA_DADOS = "Planilha1"
    ABA_HISTORICO = "HISTORICO_LOGS"
    
    # Parâmetros de Tolerância
    TOLERANCIA_PERCENTUAL = 0.006  # 0.6% (Padrão ANP costuma ser rigoroso)
    TOLERANCIA_MINIMA_LITROS = 50.0 # Mínimo absoluto para tanques vazios
    VOLUME_CORTE_TOLERANCIA = 1000.0 # Abaixo disso, usa tolerância absoluta
    
    # Segurança
    NIVEL_ALERTA_TRANSBORDO = 0.95 # 95% da capacidade

# =============================================================================
# 2. CAMADA DE DOMÍNIO (Entidades e Tipos)
# =============================================================================

class StatusValidacao(Enum):
    OK = "OK"
    ALERTA = "ALERTA"
    CRITICO = "CRITICO"

class Turno(Enum):
    MANHA = "MANHA"
    TARDE = "TARDE"
    NOITE = "NOITE"

@dataclass(frozen=True)
class Tanque:
    """Entidade que representa a estrutura física."""
    id: str
    combustivel: str
    capacidade: float
    linha_excel: int

@dataclass
class MedicaoContexto:
    """DTO contendo todos os dados necessários para validar uma medição."""
    tanque: Tanque
    leitura_atual: float
    leitura_anterior: float # Referência (Abertura ou turno anterior)
    volume_descarga: float  # Entregas recebidas no turno
    turno: Turno
    operador: str
    data_hora: datetime.datetime = datetime.datetime.now()

    @property
    def volume_esperado(self) -> float:
        """Regra: Volume Esperado = Leitura Anterior + Descargas"""
        return self.leitura_anterior + self.volume_descarga

    @property
    def diferenca(self) -> float:
        """Regra: Diferença = Atual - Esperado"""
        return self.leitura_atual - self.volume_esperado

    @property
    def ocupacao_percentual(self) -> float:
        return (self.leitura_atual / self.tanque.capacidade) * 100 if self.tanque.capacidade > 0 else 0

@dataclass
class ResultadoValidacao:
    """Objeto de valor que representa o veredito da validação."""
    contexto: MedicaoContexto
    status: StatusValidacao
    mensagem_curta: str
    mensagem_detalhada: str
    tolerancia_aplicada: float

# =============================================================================
# 3. CAMADA DE REGRAS DE NEGÓCIO (Domain Services)
# =============================================================================

class RegrasValidacao:
    """Motor de regras puro. Não acessa disco, não imprime na tela."""

    @staticmethod
    def calcular_tolerancia(volume_esperado: float) -> float:
        """Define qual tolerância aplicar baseada no volume."""
        if volume_esperado < Config.VOLUME_CORTE_TOLERANCIA:
            return Config.TOLERANCIA_MINIMA_LITROS
        return volume_esperado * Config.TOLERANCIA_PERCENTUAL

    @classmethod
    def validar(cls, ctx: MedicaoContexto) -> ResultadoValidacao:
        # 1. Regras Críticas (Físicas/Segurança)
        if ctx.leitura_atual < 0:
            return ResultadoValidacao(
                contexto=ctx,
                status=StatusValidacao.CRITICO,
                mensagem_curta="VOLUME NEGATIVO",
                mensagem_detalhada=f"Leitura impossível ({ctx.leitura_atual} L). Verifique sensor/vareta.",
                tolerancia_aplicada=0
            )

        if ctx.leitura_atual > ctx.tanque.capacidade:
            excesso = ctx.leitura_atual - ctx.tanque.capacidade
            return ResultadoValidacao(
                contexto=ctx,
                status=StatusValidacao.CRITICO,
                mensagem_curta="TRANSBORDO",
                mensagem_detalhada=f"Volume excede capacidade em {excesso:.1f} L. RISCO AMBIENTAL.",
                tolerancia_aplicada=0
            )

        # 2. Regras de Negócio (Variação de Estoque)
        tolerancia = cls.calcular_tolerancia(ctx.volume_esperado)
        diferenca_abs = abs(ctx.diferenca)

        if diferenca_abs <= tolerancia:
            # Situação Normal
            if ctx.ocupacao_percentual >= (Config.NIVEL_ALERTA_TRANSBORDO * 100):
                return ResultadoValidacao(
                    contexto=ctx,
                    status=StatusValidacao.ALERTA,
                    mensagem_curta="TANQUE CHEIO",
                    mensagem_detalhada="Tanque próximo do limite de segurança (95%). Cuidado na descarga.",
                    tolerancia_aplicada=tolerancia
                )
            
            return ResultadoValidacao(
                contexto=ctx,
                status=StatusValidacao.OK,
                mensagem_curta="NORMAL",
                mensagem_detalhada="Variação dentro da tolerância permitida.",
                tolerancia_aplicada=tolerancia
            )
        
        # 3. Análise de Variação (Fora da tolerância)
        tipo_var = "SOBRA" if ctx.diferenca > 0 else "FALTA"
        severidade = StatusValidacao.CRITICO if diferenca_abs > (tolerancia * 3) else StatusValidacao.ALERTA
        
        msg_detalhada = (
            f"{tipo_var} de {diferenca_abs:.1f} L (Tolerância: {tolerancia:.1f} L). "
            f"Possível {'descarga não lançada' if ctx.diferenca > 0 else 'venda não registrada/vazamento'}."
        )

        return ResultadoValidacao(
            contexto=ctx,
            status=severidade,
            mensagem_curta=f"{tipo_var} {severidade.value}",
            mensagem_detalhada=msg_detalhada,
            tolerancia_aplicada=tolerancia
        )

# =============================================================================
# 4. CAMADA DE INFRAESTRUTURA (Persistência Excel)
# =============================================================================

class RepositorioExcel:
    """Encapsula toda complexidade de ler/escrever no arquivo."""
    
    def __init__(self):
        self.arquivo = Config.ARQUIVO_DADOS
        self.lock = FileLock(Config.LOCK_FILE, timeout=5)

    def _get_workbook(self, read_only=False, data_only=True):
        if not os.path.exists(self.arquivo):
            return openpyxl.Workbook()
        return openpyxl.load_workbook(self.arquivo, read_only=read_only, data_only=data_only)

    def ler_dados_tanque(self, linha: int) -> Dict[str, float]:
        """Lê referência e descarga de uma linha específica."""
        try:
            with self.lock:
                wb = self._get_workbook(read_only=True, data_only=True)
                ws = wb[Config.ABA_DADOS]
                
                def safe_float(col):
                    val = ws[f"{col}{linha}"].value
                    try: return float(val) if val is not None else 0.0
                    except: return 0.0

                return {
                    "referencia": safe_float("D"), # Coluna Referência
                    "descarga": safe_float("C")    # Coluna Descarga
                }
        except Timeout:
            logger.error("Arquivo Excel bloqueado por outro processo.")
            raise
        except Exception as e:
            logger.error(f"Erro leitura Excel: {e}")
            return {"referencia": 0.0, "descarga": 0.0}

    def atualizar_dados(self, linha: int, medicao: float, status: str, atualizar_referencia: bool):
        """Grava a medição atual, status e opcionalmente atualiza a referência."""
        try:
            with self.lock:
                wb = self._get_workbook(read_only=False, data_only=False)
                if Config.ABA_DADOS not in wb.sheetnames:
                    wb.create_sheet(Config.ABA_DADOS)
                
                ws = wb[Config.ABA_DADOS]
                ws[f"E{linha}"] = medicao      # Coluna Atual
                ws[f"I{linha}"] = status       # Coluna Status
                
                if atualizar_referencia:
                    ws[f"D{linha}"] = medicao  # Atualiza Referência para próximo turno
                
                wb.save(self.arquivo)
        except Exception as e:
            logger.error(f"Erro gravação Excel: {e}")

    def registrar_log(self, res: ResultadoValidacao):
        """Adiciona linha na aba de histórico."""
        try:
            with self.lock:
                wb = self._get_workbook(read_only=False, data_only=False)
                if Config.ABA_HISTORICO not in wb.sheetnames:
                    ws = wb.create_sheet(Config.ABA_HISTORICO)
                    ws.append(["Data", "Turno", "Tanque", "Medido", "Esperado", "Diff", "Status", "Msg"])
                else:
                    ws = wb[Config.ABA_HISTORICO]
                
                ctx = res.contexto
                ws.append([
                    ctx.data_hora.strftime("%Y-%m-%d %H:%M"),
                    ctx.turno.value,
                    ctx.tanque.id,
                    ctx.leitura_atual,
                    ctx.volume_esperado,
                    ctx.diferenca,
                    res.status.value,
                    res.mensagem_detalhada
                ])
                wb.save(self.arquivo)
        except Exception as e:
            logger.error(f"Erro log histórico: {e}")

# =============================================================================
# 5. CAMADA DE APLICAÇÃO (Use Cases)
# =============================================================================

class ProcessadorValidacao:
    """Coordena o fluxo: Pega dados -> Valida -> Salva -> Retorna Resultado."""
    
    def __init__(self):
        self.repo = RepositorioExcel()

    def processar(self, tanque: Tanque, volume_medido: float, turno: Turno, operador: str) -> ResultadoValidacao:
        # 1. Buscar dados de infraestrutura
        dados_excel = self.repo.ler_dados_tanque(tanque.linha_excel)
        
        # 2. Montar contexto
        contexto = MedicaoContexto(
            tanque=tanque,
            leitura_atual=volume_medido,
            leitura_anterior=dados_excel["referencia"],
            volume_descarga=dados_excel["descarga"],
            turno=turno,
            operador=operador
        )
        
        # 3. Aplicar regras
        resultado = RegrasValidacao.validar(contexto)
        
        # 4. Persistir
        # Se for turno da manhã, atualizamos a referência para o dia
        atualizar_ref = (turno == Turno.MANHA)
        
        self.repo.atualizar_dados(
            linha=tanque.linha_excel,
            medicao=volume_medido,
            status=resultado.status.value,
            atualizar_referencia=atualizar_ref
        )
        
        self.repo.registrar_log(resultado)
        
        return resultado

# =============================================================================
# 6. CAMADA DE INTERFACE (Terminal UI)
# =============================================================================

class TerminalUI:
    """Responsável por toda a saída visual para o operador."""
    
    @staticmethod
    def _barra_progresso(percentual: float, largura: int = 20) -> str:
        """Gera uma barra visual [|||||     ]"""
        cheios = int((percentual / 100) * largura)
        cheios = min(cheios, largura) # Trava em 100%
        vazios = largura - cheios
        return f"[{'|' * cheios}{' ' * vazios}] {percentual:5.1f}%"

    @staticmethod
    def _cor_status(status: StatusValidacao) -> str:
        """Retorna símbolo visual baseado no status."""
        if status == StatusValidacao.OK:
            return "✓ OK"
        elif status == StatusValidacao.ALERTA:
            return "⚠️  ALERTA"
        elif status == StatusValidacao.CRITICO:
            return "❌ CRÍTICO"
        return "?"

    @staticmethod
    def cabecalho(turno: Turno, operador: str):
        os.system('cls' if os.name == 'nt' else 'clear')
        print("=" * 80)
        print(f" {Config.NOME_POSTO:^78} ")
        print("=" * 80)
        print(f" DATA: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} | TURNO: {turno.value:<10} | OPERADOR: {operador}")
        print("-" * 80)
        print(f"{'TANQUE':<15} {'COMBUSTÍVEL':<12} {'STATUS':<10} {'MEDIDO (L)':>12} {'DIFERENÇA':>12}")
        print("-" * 80)

    @staticmethod
    def mostrar_linha_resumo(res: ResultadoValidacao):
        ctx = res.contexto
        simbolo = TerminalUI._cor_status(res.status)
        print(f"{ctx.tanque.id:<15} {ctx.tanque.combustivel:<12} {simbolo:<10} {ctx.leitura_atual:>12.1f} {ctx.diferenca:>12.1f}")

    @staticmethod
    def mostrar_detalhes(resultados: List[ResultadoValidacao]):
        print("\n" + "=" * 80)
        print(" DETALHAMENTO DA VALIDAÇÃO")
        print("=" * 80)
        
        tem_critico = False
        
        for res in resultados:
            ctx = res.contexto
            print(f"\n>> TANQUE: {ctx.tanque.id} ({ctx.tanque.combustivel})")
            print(f"   Status: {TerminalUI._cor_status(res.status)}")
            print(f"   Nível:  {TerminalUI._barra_progresso(ctx.ocupacao_percentual)}")
            print(f"   ------------------------------------------------------------")
            print(f"   Esperado: {ctx.volume_esperado:.1f} L (Ref: {ctx.leitura_anterior:.0f} + Desc: {ctx.volume_descarga:.0f})")
            print(f"   Medido:   {ctx.leitura_atual:.1f} L")
            print(f"   Diff:     {ctx.diferenca:+.1f} L (Tol: {res.tolerancia_aplicada:.1f})")
            
            if res.status != StatusValidacao.OK:
                print(f"   DIAGNÓSTICO: {res.mensagem_detalhada.upper()}")
                if res.status == StatusValidacao.CRITICO:
                    tem_critico = True

        print("\n" + "=" * 80)
        if tem_critico:
            print(" AÇÃO NECESSÁRIA: EXISTEM TANQUES COM STATUS CRÍTICO!")
            print(" CONTATE O GERENTE IMEDIATAMENTE.")
        else:
            print(" OPERAÇÃO FINALIZADA. DADOS SALVOS COM SUCESSO.")
        print("=" * 80 + "\n")

# =============================================================================
# 7. SIMULAÇÃO E SETUP (Main)
# =============================================================================

def setup_arquivo_teste():
    """Cria o arquivo Excel base para a simulação funcionar."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = Config.ABA_DADOS
    
    # Cabeçalho Técnico
    headers = ["Tanque", "Combustível", "Descarga", "Referencia", "Atual", "", "", "", "Status"]
    ws.append(headers)
    ws.append([]) # Linha vazia
    
    # Dados Iniciais (Linhas 3, 4, 5, 6)
    # Ref inicial igual para todos para facilitar teste
    dados_iniciais = [
        ("GAS 1", "GASOLINA", 0, 15000), # Linha 3
        ("ETANOL", "ETANOL", 0, 20000),  # Linha 4
        ("S500", "DIESEL", 0, 10000),    # Linha 5
        ("S10", "DIESEL", 0, 12000)      # Linha 6
    ]
    
    for i, (nome, comb, desc, ref) in enumerate(dados_iniciais, start=3):
        ws[f"A{i}"] = nome
        ws[f"B{i}"] = comb
        ws[f"C{i}"] = desc
        ws[f"D{i}"] = ref
        ws[f"E{i}"] = ref # Inicialmente igual
        ws[f"I{i}"] = "OK"

    wb.save(Config.ARQUIVO_DADOS)

def executar_sistema():
    setup_arquivo_teste()
    
    # 1. Definição da Planta (Tanques)
    tanques = [
        Tanque("GAS 1", "GAS COMUM", 20000, 3),
        Tanque("ETANOL", "ETANOL", 30000, 4),
        Tanque("S500", "DIESEL S500", 20000, 5),
        Tanque("S10", "DIESEL S10", 20000, 6)
    ]
    
    app = ProcessadorValidacao()
    ui = TerminalUI()
    
    # --- SIMULAÇÃO: TURNO TARDE (Com Problemas) ---
    # Cenário:
    # GAS 1: Normal
    # ETANOL: Sobra (Descarga esquecida?)
    # S500: Falta Crítica (Vazamento?)
    # S10: Transbordo
    
    # Injetando Descargas no Excel (Infra)
    repo = RepositorioExcel()
    repo.atualizar_dados(4, 20000, "OK", False) # Reset
    wb = openpyxl.load_workbook(Config.ARQUIVO_DADOS)
    ws = wb[Config.ABA_DADOS]
    ws["C4"] = 5000 # Descarga no Etanol
    ws["D4"] = 20000 # Ref Etanol
    wb.save(Config.ARQUIVO_DADOS)
    
    medicoes_turno = {
        "GAS 1": 15010,  # Ref 15000 -> OK
        "ETANOL": 25100, # Ref 20000 + 5000 = 25000 -> OK (Sobra pequena)
        "S500": 9500,    # Ref 10000 -> Falta 500L (CRITICO)
        "S10": 20100     # Cap 20000 -> Transbordo (CRITICO)
    }
    
    resultados = []
    
    ui.cabecalho(Turno.TARDE, "JOAO SILVA")
    
    for t in tanques:
        res = app.processar(t, medicoes_turno[t.id], Turno.TARDE, "JOAO SILVA")
        resultados.append(res)
        ui.mostrar_linha_resumo(res)
        
    ui.mostrar_detalhes(resultados)

if __name__ == "__main__":
    executar_sistema()
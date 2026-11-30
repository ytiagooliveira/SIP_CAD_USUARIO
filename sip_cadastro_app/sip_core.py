"""
Núcleo da integração com o SIP (sem interface gráfica).

Fluxo, para cada planilha:
  1) replicarUsuario               -> cadastra o usuário
  2) carregarUsuariosSemPermissao  -> descobre o IdUsuario (id_sip) de cada um, casando pela sigla
  3) replicarPermissao             -> atribui o perfil/unidade usando o IdUsuario

Os envelopes SOAP são os mesmos dos scripts que já funcionam (cadastro, listar_usuarios_s_per e
replicarPermissao).
"""
from __future__ import annotations

import re
import threading
import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Callable, Optional
from xml.sax.saxutils import escape

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

URL_HOMOLOGACAO = "https://homologasei.prodemge.gov.br/sip/ws/SipWS.php"

# Na resposta de carregarUsuariosSemPermissao cada usuário vem como pares chave/valor "0".."9".
CHAVE_API_ID_SIP = "0"
CHAVE_API_SIGLA = "3"

TIMEOUT = 60
TIMEOUT_BUSCA = 180      # a consulta de 'usuários sem permissão' pode ser lenta
TENTATIVAS_BUSCA = 3     # repete em caso de timeout/erro de conexão
PAUSA = 0.2
FALHAS_SEGUIDAS_MAX = 3  # para tudo se o servidor ficar inacessível

# Status do cadastro que permitem seguir para a busca do id (a busca confirma se o usuário existe)
CADASTRO_SEGUE = ("OK", "JA_EXISTE", "VERIFICAR")


class ErroPlanilha(Exception):
    pass


# --------------------------------------------------------------------------- dados

@dataclass
class Linha:
    n: int                      # número da linha na planilha (Excel)
    cpf: str = ""
    sigla: str = ""
    nome: str = ""
    id_orgao: str = ""
    id_unidade: str = ""
    id_perfil: str = ""
    id_sistema: str = ""
    sta_operacao: str = ""
    anterior: str = ""          # status_final lido da planilha (execução anterior)
    pular: bool = False
    erros: list = field(default_factory=list)
    avisos: list = field(default_factory=list)
    id_sip: str = ""
    st_cadastro: str = ""
    st_busca: str = ""
    st_permissao: str = ""
    status_final: str = ""
    detalhe: str = ""
    retorno: str = ""


@dataclass
class Config:
    url: str
    chave: str
    id_sistema: str = ""
    id_perfil: str = ""
    sta_operacao: str = "A"
    verificar_ssl: bool = True
    pular_concluidas: bool = True
    pausa: float = PAUSA


# Colunas aceitas na planilha (minúsculas) -> campo interno
ALIASES = {
    "cpf": "cpf",
    "sigla": "sigla",
    "nome": "nome",
    "id_orgao": "id_orgao", "idorgao": "id_orgao",
    "id_unidade": "id_unidade", "idunidade": "id_unidade",
    "id_perfil": "id_perfil", "idperfil": "id_perfil",
    "sistema": "id_sistema", "id_sistema": "id_sistema", "idsistema": "id_sistema",
    "staoperacao": "sta_operacao", "sta_operacao": "sta_operacao",
    "status_final": "anterior",
}
OBRIGATORIAS = ("cpf", "sigla", "nome", "id_orgao", "id_unidade")


# --------------------------------------------------------------------------- utilidades

def texto(valor) -> str:
    """Converte o valor de uma célula em texto limpo (ids numéricos, datas do Excel)."""
    if valor is None:
        return ""
    if isinstance(valor, (datetime, date)):
        return valor.strftime("%d/%m/%Y")
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def cpf_valido(c: str) -> bool:
    if len(c) != 11 or not c.isdigit() or c == c[0] * 11:
        return False
    for i in (9, 10):
        soma = sum(int(c[k]) * (i + 1 - k) for k in range(i))
        if (soma * 10 % 11) % 10 != int(c[i]):
            return False
    return True


def normalizar_sigla(valor) -> str:
    """Deixa a sigla comparável: maiúscula, sem pontuação e, se numérica, sem zeros à esquerda."""
    t = re.sub(r"[.\-\s]", "", texto(valor)).upper()
    if t.isdigit():
        t = t.lstrip("0") or "0"
    return t


def hoje() -> str:
    return date.today().strftime("%d/%m/%Y")


# --------------------------------------------------------------------------- planilha

def ler_planilha(caminho) -> list[Linha]:
    caminho = Path(caminho)
    try:
        wb = load_workbook(caminho, read_only=True, data_only=True)
    except PermissionError:
        raise ErroPlanilha("Não consegui abrir a planilha. Feche-a no Excel e tente de novo.")
    except Exception as e:
        raise ErroPlanilha(f"Não consegui ler a planilha ({e}). Use um arquivo .xlsx.")
    try:
        linhas_xl = wb.worksheets[0].iter_rows(values_only=True)
        primeira = next(linhas_xl, None)
        if primeira is None:
            raise ErroPlanilha("A planilha está vazia.")
        cabecalho = [texto(c).lower() for c in primeira]
        mapa = {}  # campo interno -> índice da coluna
        for i, nome in enumerate(cabecalho):
            campo = ALIASES.get(nome)
            if campo and campo not in mapa:
                mapa[campo] = i
        ausentes = [c for c in OBRIGATORIAS if c not in mapa]
        if ausentes:
            raise ErroPlanilha(
                "Colunas obrigatórias não encontradas: " + ", ".join(ausentes)
                + ".\nCabeçalhos lidos: " + ", ".join(c for c in cabecalho if c))

        linhas = []
        for n, linha in enumerate(linhas_xl, start=2):
            if not linha or all(texto(c) == "" for c in linha):
                continue

            def val(campo):
                i = mapa.get(campo)
                return texto(linha[i]) if i is not None and i < len(linha) else ""

            cpf = re.sub(r"\D", "", val("cpf"))
            linhas.append(Linha(
                n=n,
                cpf=cpf.zfill(11) if cpf else "",
                sigla=val("sigla"), nome=val("nome"),
                id_orgao=val("id_orgao"), id_unidade=val("id_unidade"),
                id_perfil=val("id_perfil"), id_sistema=val("id_sistema"),
                sta_operacao=val("sta_operacao"), anterior=val("anterior").upper(),
            ))
        if not linhas:
            raise ErroPlanilha("Nenhuma linha de dados encontrada na planilha.")
        return linhas
    finally:
        wb.close()


def preparar(linhas: list[Linha], cfg: Config) -> None:
    """Aplica os valores padrão e valida. Preenche .erros (bloqueiam) e .avisos (só informam)."""
    cont_cpf, cont_sigla = {}, {}
    for l in linhas:
        cont_cpf[l.cpf] = cont_cpf.get(l.cpf, 0) + 1
        cont_sigla[normalizar_sigla(l.sigla)] = cont_sigla.get(normalizar_sigla(l.sigla), 0) + 1

    for l in linhas:
        l.erros, l.avisos = [], []
        l.pular = bool(cfg.pular_concluidas and l.anterior == "CONCLUIDO")
        # valores padrão da tela quando a coluna não existe ou a célula está vazia
        l.id_sistema = l.id_sistema or cfg.id_sistema
        l.id_perfil = l.id_perfil or cfg.id_perfil
        l.sta_operacao = l.sta_operacao or cfg.sta_operacao

        if not l.cpf:
            l.erros.append("cpf vazio")
        elif len(l.cpf) > 11:
            l.erros.append("cpf com mais de 11 dígitos")
        elif not cpf_valido(l.cpf):
            l.avisos.append("cpf com dígito verificador inválido")
        for campo, rotulo in (("sigla", "sigla"), ("nome", "nome"), ("id_orgao", "id_orgao"),
                              ("id_unidade", "id_unidade"), ("id_perfil", "id_perfil"),
                              ("id_sistema", "sistema"), ("sta_operacao", "staoperacao")):
            if not getattr(l, campo):
                l.erros.append(f"{rotulo} vazio")
        if l.cpf and cont_cpf[l.cpf] > 1:
            l.avisos.append("cpf repetido na planilha")
        sn = normalizar_sigla(l.sigla)
        if sn and cont_sigla[sn] > 1:
            l.avisos.append("sigla repetida na planilha")


# --------------------------------------------------------------------------- SOAP

class ClienteSip:
    def __init__(self, url: str, verificar_ssl: bool = True, timeout: int = TIMEOUT):
        self.url = url
        self.timeout = timeout
        self.sessao = requests.Session()
        self.sessao.headers.update({"Content-Type": "text/xml; charset=utf-8",
                                    "SOAPAction": "sipnsAction"})
        self.sessao.verify = verificar_ssl
        if not verificar_ssl:
            try:
                import urllib3
                urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            except Exception:
                pass

    def enviar(self, xml: str, timeout: Optional[int] = None) -> tuple[int, str]:
        r = self.sessao.post(self.url, data=xml.encode("utf-8"), timeout=timeout or self.timeout)
        return r.status_code, r.text


def envelope_cadastro(chave: str, l: Linha) -> str:
    return f"""<soapenv:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
 xmlns:xsd="http://www.w3.org/2001/XMLSchema"
 xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
 xmlns:sip="sipns" xmlns:soapenc="http://schemas.xmlsoap.org/soap/encoding/">
 <soapenv:Header/><soapenv:Body>
 <sip:replicarUsuario soapenv:encodingStyle="http://schemas.xmlsoap.org/soap/encoding/">
  <ChaveAcesso xsi:type="xsd:string">{escape(chave)}</ChaveAcesso>
  <Usuarios soapenc:arrayType="sip:Usuario[1]" xsi:type="soapenc:Array">
   <item xsi:type="sip:Usuario">
    <StaOperacao>C</StaOperacao>
    <IdOrigem>{escape(l.cpf)}</IdOrigem>
    <IdUnidade>{escape(l.id_unidade)}</IdUnidade>
    <IdOrgao>{escape(l.id_orgao)}</IdOrgao>
    <Sigla>{escape(l.sigla)}</Sigla>
    <Nome>{escape(l.nome)}</Nome>
    <NomeSocial></NomeSocial>
    <Cpf></Cpf>
    <Email></Email>
   </item>
  </Usuarios>
 </sip:replicarUsuario></soapenv:Body></soapenv:Envelope>"""


def envelope_listar(chave: str, id_sistema: str, data_inicial: str, id_orgao_usuario: str = "",
                     id_origem: str = "", sigla: str = "") -> str:
    """XML do listar_usuarios_s_per. Sem filtros traz TODOS os usuários sem permissão (lento);
    filtrando por órgão + CPF (IdOrigemUsuario) ou sigla a resposta é imediata."""
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
 xmlns:xsd="http://www.w3.org/2001/XMLSchema"
 xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
 xmlns:sip="sipns">
   <soapenv:Header/>
   <soapenv:Body>
      <sip:carregarUsuariosSemPermissao soapenv:encodingStyle="http://schemas.xmlsoap.org/soap/encoding/">
         <ChaveAcesso xsi:type="xsd:string">{escape(chave)}</ChaveAcesso>
         <IdSistema xsi:type="xsd:long">{escape(id_sistema)}</IdSistema>
         <IdOrgao></IdOrgao>
         <IdUnidade></IdUnidade>
         <IdOrgaoUsuario xsi:type="xsd:string">{escape(id_orgao_usuario)}</IdOrgaoUsuario>
         <IdUsuario xsi:type="xsd:string"></IdUsuario>
         <IdOrigemUsuario xsi:type="xsd:string">{escape(id_origem)}</IdOrigemUsuario>
         <SiglaUsuario xsi:type="xsd:string">{escape(sigla)}</SiglaUsuario>
         <DataInicial xsi:type="xsd:string">{escape(data_inicial)}</DataInicial>
         <DataFinal xsi:nil="true"/>
      </sip:carregarUsuariosSemPermissao>
   </soapenv:Body>
</soapenv:Envelope>"""


def envelope_permissao(chave: str, l: Linha, data_inicial: str) -> str:
    return f"""<soapenv:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/" xmlns:sip="sipns" xmlns:SOAP-ENC="http://schemas.xmlsoap.org/soap/encoding/">
   <soapenv:Header/>
   <soapenv:Body>
      <sip:replicarPermissao soapenv:encodingStyle="http://schemas.xmlsoap.org/soap/encoding/">
         <ChaveAcesso xsi:type="xsd:string">{escape(chave)}</ChaveAcesso>
         <Permissoes xsi:type="sip:ArrayOfPermissoes" SOAP-ENC:arrayType="sip:Permissao[1]">
            <item xsi:type="sip:Permissao">
               <StaOperacao xsi:type="xsd:string">{escape(l.sta_operacao)}</StaOperacao>
               <IdSistema xsi:type="xsd:string">{escape(l.id_sistema)}</IdSistema>
               <IdOrgaoUsuario xsi:type="xsd:string">{escape(l.id_orgao)}</IdOrgaoUsuario>
               <IdUsuario xsi:type="xsd:string">{escape(l.id_sip)}</IdUsuario>
               <IdOrigemUsuario xsi:type="xsd:string">{escape(l.cpf)}</IdOrigemUsuario>
               <IdOrgaoUnidade xsi:type="xsd:string">{escape(l.id_orgao)}</IdOrgaoUnidade>
               <IdUnidade xsi:type="xsd:string">{escape(l.id_unidade)}</IdUnidade>
               <IdOrigemUnidade xsi:type="xsd:string"></IdOrigemUnidade>
               <IdPerfil xsi:type="xsd:string">{escape(l.id_perfil)}</IdPerfil>
               <DataInicial xsi:type="xsd:string">{escape(data_inicial)}</DataInicial>
               <DataFinal xsi:type="xsd:string"></DataFinal>
               <SinSubunidades xsi:type="xsd:string">N</SinSubunidades>
            </item>
         </Permissoes>
      </sip:replicarPermissao>
   </soapenv:Body>
</soapenv:Envelope>"""


def _fault(resposta: str) -> Optional[str]:
    m = re.search(r"<faultstring[^>]*>(.*?)</faultstring>", resposta, re.S)
    return m.group(1).strip() if m else None


def classificar_cadastro(resposta: str) -> tuple[str, str]:
    falha = _fault(resposta)
    if falha:
        if "existe outro usu" in falha.lower():
            return "JA_EXISTE", falha
        return "ERRO", falha
    if re.search(r">\s*(true|1)\s*<", resposta, re.I):
        return "OK", ""
    return "VERIFICAR", resposta[:300]


def classificar_permissao(resposta: str) -> tuple[str, str]:
    falha = _fault(resposta)
    if falha:
        return "ERRO", falha
    if re.search(r">\s*(true|1)\s*<", resposta, re.I):
        return "OK", ""
    return "VERIFICAR", resposta[:300]


def _sem_ns(tag: str) -> str:
    return tag.split("}", 1)[-1]


def _par_chave_valor(item):
    campos = {_sem_ns(c.tag): c for c in item}
    if set(campos) == {"key", "value"} and all(len(list(c)) == 0 for c in campos.values()):
        return (campos["key"].text or "").strip(), (campos["value"].text or "").strip()
    return None


def extrair_usuarios(resposta: str) -> tuple[str, str, list[dict]]:
    """Devolve (status, detalhe, usuarios); cada usuário é um dict {"0": id, "3": sigla, ...}."""
    falha = _fault(resposta)
    if falha:
        return "ERRO", falha, []
    try:
        raiz = ET.fromstring(resposta)
    except ET.ParseError:
        return "VERIFICAR", resposta[:300], []

    usuarios = []
    # formato chave/valor: cada usuário é um grupo de <item><key>0..9</key><value>..</value></item>
    for el in raiz.iter():
        filhos = list(el)
        pares = [_par_chave_valor(f) for f in filhos]
        if filhos and all(p is not None for p in pares):
            usuarios.append(dict(pares))
    # alternativa: registro "folha" com campos simples
    if not usuarios:
        for el in raiz.iter():
            filhos = list(el)
            if filhos and all(len(list(f)) == 0 for f in filhos) and (
                    _sem_ns(el.tag) == "item" or len(filhos) >= 2):
                usuarios.append({_sem_ns(f.tag): (f.text or "").strip() for f in filhos})
    if usuarios:
        return "OK", f"{len(usuarios)} usuário(s)", usuarios
    return "SEM_RESULTADO", resposta[:300], []


# --------------------------------------------------------------------------- pipeline

def _nop(*a, **k):
    pass


def _buscar_usuario(cli: "ClienteSip", cfg: Config, l: Linha, data: str, log: Callable):
    """Consulta 'usuários sem permissão' filtrada para UM usuário (CPF + órgão; se não achar, sigla).
    Repete em caso de timeout. Devolve (status, detalhe, usuarios)."""
    tentativas_filtro = [
        dict(id_orgao_usuario=l.id_orgao, id_origem=l.cpf),
        dict(id_orgao_usuario=l.id_orgao, sigla=l.sigla),
    ]
    status, det, usuarios = "SEM_RESULTADO", "", []
    for filtro in tentativas_filtro:
        for tentativa in range(1, TENTATIVAS_BUSCA + 1):
            try:
                _, resp = cli.enviar(envelope_listar(cfg.chave, l.id_sistema, data, **filtro),
                                     timeout=TIMEOUT_BUSCA)
                status, det, usuarios = extrair_usuarios(resp)
                break
            except requests.RequestException as e:
                status, det, usuarios = "ERRO_CONEXAO", str(e)[:200], []
                log(f"{l.sigla}: busca falhou (tentativa {tentativa}/{TENTATIVAS_BUSCA}): {det[:100]}", "aviso")
                time.sleep(2 * tentativa)
        if status == "ERRO_CONEXAO" or usuarios:
            break
    return status, det, usuarios


def processar(linhas: list[Linha], cfg: Config,
              log: Callable = _nop, progresso: Callable = _nop,
              cancelar: Optional[threading.Event] = None) -> dict:
    """Executa as 3 etapas. Atualiza as próprias Linha e devolve um resumo {status_final: qtd}."""
    cancelar = cancelar or threading.Event()
    cli = ClienteSip(cfg.url, cfg.verificar_ssl)
    data = hoje()
    parou = ""  # motivo, se o processo foi interrompido

    alvo = [l for l in linhas if not l.pular]
    for l in linhas:
        if l.pular:
            l.status_final = "CONCLUIDO"
            l.detalhe = "Já concluída em execução anterior (pulada)"

    # ---------------- Etapa 1: cadastro
    total = len(alvo)
    falhas = 0
    log(f"Etapa 1/3: cadastrando {total} usuário(s)…", "etapa")
    for i, l in enumerate(alvo, start=1):
        if cancelar.is_set():
            parou = "cancelado pelo usuário"
            break
        progresso(1, i - 1, total, f"Etapa 1/3 · cadastrando ({i}/{total})")
        rot = f"[{i}/{total}] {l.sigla or l.cpf}"
        if l.erros:
            l.st_cadastro, l.detalhe = "DADOS_INCOMPLETOS", "; ".join(l.erros)
            log(f"{rot}: DADOS_INCOMPLETOS ({l.detalhe})", "erro")
            continue
        try:
            _, resp = cli.enviar(envelope_cadastro(cfg.chave, l))
            l.st_cadastro, det = classificar_cadastro(resp)
            falhas = 0
        except requests.RequestException as e:
            l.st_cadastro, det = "ERRO_CONEXAO", str(e)[:200]
            falhas += 1
        l.detalhe = det
        nivel = "ok" if l.st_cadastro in ("OK", "JA_EXISTE") else (
            "aviso" if l.st_cadastro == "VERIFICAR" else "erro")
        log(f"{rot}: cadastro {l.st_cadastro}" + (f" - {det[:160]}" if det and nivel != "ok" else ""), nivel)
        if falhas >= FALHAS_SEGUIDAS_MAX:
            parou = "servidor inacessível (3 falhas de conexão seguidas)"
            break
        time.sleep(cfg.pausa)
    progresso(1, total, total, "Etapa 1/3 · cadastro concluído")

    # ---------------- Etapa 2: busca do IdUsuario
    cand = [l for l in alvo if l.st_cadastro in CADASTRO_SEGUE]
    if cand and not parou:
        log(f"Etapa 2/3: buscando o ID do SIP de {len(cand)} usuário(s) (consulta por usuário)…", "etapa")
        total2 = len(cand)
        falhas = 0
        for i, l in enumerate(cand, start=1):
            if cancelar.is_set():
                parou = "cancelado pelo usuário"
                break
            progresso(2, i - 1, total2, f"Etapa 2/3 · buscando ID ({i}/{total2})")
            rot = f"[{i}/{total2}] {l.sigla}"
            status, det, usuarios = _buscar_usuario(cli, cfg, l, data, log)
            if status == "ERRO_CONEXAO":
                falhas += 1
            else:
                falhas = 0
            if status in ("ERRO", "ERRO_CONEXAO", "VERIFICAR"):
                l.st_busca, l.detalhe = "ERRO_BUSCA", det
                log(f"{rot}: busca {status} - {det[:200]}", "erro")
                if falhas >= FALHAS_SEGUIDAS_MAX:
                    parou = "servidor inacessível (3 falhas de conexão seguidas)"
                    break
                continue
            sg_alvo = normalizar_sigla(l.sigla)
            achados = {}
            for u in usuarios:
                if normalizar_sigla(u.get(CHAVE_API_SIGLA, "")) == sg_alvo:
                    idu = texto(u.get(CHAVE_API_ID_SIP, ""))
                    if idu:
                        achados[idu] = u
            if len(achados) == 1:
                idu, u = next(iter(achados.items()))
                l.id_sip, l.st_busca = idu, "OK"
                l.retorno = "; ".join(f"{a}={b}" for a, b in u.items())
                log(f"{rot}: id_sip {idu}", "ok")
            elif len(achados) > 1:
                l.st_busca = "AMBIGUO"
                l.detalhe = ("Mais de um usuário sem permissão com esta sigla (ids "
                             + ", ".join(achados) + "). Atribua manualmente.")
                log(f"{rot}: AMBIGUO ({', '.join(achados)})", "erro")
            else:
                l.st_busca = "NAO_ENCONTRADO"
                l.detalhe = ("Não está na lista de usuários sem permissão deste sistema "
                             "(pode já ter permissão, ou o cadastro não foi efetivado).")
                log(f"{rot}: NAO_ENCONTRADO na lista de usuários sem permissão", "aviso")
            time.sleep(cfg.pausa)
        progresso(2, total2, total2, "Etapa 2/3 · busca concluída")

    # ---------------- Etapa 3: permissão
    alvo3 = [l for l in cand if l.st_busca == "OK"]
    if alvo3 and not parou:
        total3 = len(alvo3)
        falhas = 0
        log(f"Etapa 3/3: atribuindo permissão a {total3} usuário(s)…", "etapa")
        for i, l in enumerate(alvo3, start=1):
            if cancelar.is_set():
                parou = "cancelado pelo usuário"
                break
            progresso(3, i - 1, total3, f"Etapa 3/3 · atribuindo permissão ({i}/{total3})")
            rot = f"[{i}/{total3}] {l.sigla}"
            try:
                _, resp = cli.enviar(envelope_permissao(cfg.chave, l, data))
                l.st_permissao, det = classificar_permissao(resp)
                falhas = 0
            except requests.RequestException as e:
                l.st_permissao, det = "ERRO_CONEXAO", str(e)[:200]
                falhas += 1
            l.detalhe = det
            nivel = "ok" if l.st_permissao == "OK" else ("aviso" if l.st_permissao == "VERIFICAR" else "erro")
            log(f"{rot}: permissão {l.st_permissao}" + (f" - {det[:200]}" if det else ""), nivel)
            if falhas >= FALHAS_SEGUIDAS_MAX:
                parou = "servidor inacessível (3 falhas de conexão seguidas)"
                break
            time.sleep(cfg.pausa)
        progresso(3, total3, total3, "Etapa 3/3 · permissões concluídas")

    # ---------------- status final
    for l in alvo:
        if l.st_cadastro == "":
            l.status_final = "NAO_PROCESSADO"
        elif l.st_cadastro == "DADOS_INCOMPLETOS":
            l.status_final = "DADOS_INCOMPLETOS"
        elif l.st_cadastro not in CADASTRO_SEGUE:
            l.status_final = "FALHA_CADASTRO"
        elif l.st_busca == "":
            l.status_final = "INTERROMPIDO"
        elif l.st_busca != "OK":
            l.status_final = "FALHA_BUSCA_ID"
        elif l.st_permissao == "OK":
            l.status_final = "CONCLUIDO"
        elif l.st_permissao == "":
            l.status_final = "INTERROMPIDO"
        elif l.st_permissao == "VERIFICAR":
            l.status_final = "VERIFICAR_PERMISSAO"
        else:
            l.status_final = "FALHA_PERMISSAO"
        if l.status_final == "CONCLUIDO":
            l.detalhe = ""

    if parou:
        log(f"Processo interrompido: {parou}.", "erro")
    resumo: dict = {}
    for l in linhas:
        resumo[l.status_final] = resumo.get(l.status_final, 0) + 1
    return resumo


# --------------------------------------------------------------------------- relatório / modelo

COLUNAS_RELATORIO = [
    ("linha", "n"), ("cpf", "cpf"), ("sigla", "sigla"), ("nome", "nome"),
    ("id_orgao", "id_orgao"), ("id_unidade", "id_unidade"), ("id_perfil", "id_perfil"),
    ("sistema", "id_sistema"), ("staoperacao", "sta_operacao"), ("id_sip", "id_sip"),
    ("status_cadastro", "st_cadastro"), ("status_busca_id", "st_busca"),
    ("status_permissao", "st_permissao"), ("status_final", "status_final"),
    ("detalhe", "detalhe"), ("retorno_sip", "retorno"), ("avisos", "avisos_txt"),
]
_TEXTO = {"cpf", "id_orgao", "id_unidade", "id_perfil", "sistema", "id_sip"}
_COR = {"CONCLUIDO": "D7F0DD", "OK": "D7F0DD", "JA_EXISTE": "E3F1FB",
        "VERIFICAR": "FFF1C9", "VERIFICAR_PERMISSAO": "FFF1C9", "NAO_ENCONTRADO": "FFF1C9",
        "INTERROMPIDO": "FFF1C9", "NAO_PROCESSADO": "EEEEEE"}


def gravar_relatorio(linhas: list[Linha], destino, cfg: Optional[Config] = None,
                     resumo: Optional[dict] = None) -> Path:
    destino = Path(destino)
    wb = Workbook()
    ws = wb.active
    ws.title = "Relatório"
    ws.append([c for c, _ in COLUNAS_RELATORIO])
    for cel in ws[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="1F4E79")
        cel.alignment = Alignment(vertical="center")
    for l in linhas:
        l.avisos_txt = "; ".join(l.avisos)
        ws.append([str(getattr(l, attr)) if nome in _TEXTO else getattr(l, attr)
                   for nome, attr in COLUNAS_RELATORIO])
        for j, (nome, _) in enumerate(COLUNAS_RELATORIO, start=1):
            cel = ws.cell(ws.max_row, j)
            if nome in _TEXTO:
                cel.number_format = "@"
            if nome.startswith("status_"):
                cor = _COR.get(cel.value, "F8D7DA" if cel.value else None)
                if cor:
                    cel.fill = PatternFill("solid", fgColor=cor)
    larg = {"nome": 32, "detalhe": 60, "retorno_sip": 40, "avisos": 30}
    for j, (nome, _) in enumerate(COLUNAS_RELATORIO, start=1):
        ws.column_dimensions[get_column_letter(j)].width = larg.get(nome, 16)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    rs = wb.create_sheet("Resumo")
    rs.append(["Gerado em", datetime.now().strftime("%d/%m/%Y %H:%M:%S")])
    if cfg:
        rs.append(["Serviço (URL)", cfg.url])
        rs.append(["Sistema padrão", cfg.id_sistema])
        rs.append(["Perfil padrão", cfg.id_perfil])
    rs.append(["Linhas na planilha", len(linhas)])
    rs.append([])
    rs.append(["Status final", "Quantidade"])
    for k, v in sorted((resumo or {}).items()):
        rs.append([k, v])
    rs.column_dimensions["A"].width = 24
    rs.column_dimensions["B"].width = 60
    wb.save(destino)
    return destino


def gerar_modelo(destino) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Usuarios"
    cab = ["cpf", "sigla", "nome", "id_orgao", "id_unidade", "id_perfil"]
    ws.append(cab)
    for cel in ws[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="1F4E79")
    for j, w in enumerate((16, 28, 36, 14, 14, 14), start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r in range(2, 502):  # CPF como texto, para o Excel não apagar zeros à esquerda
        ws.cell(r, 1).number_format = "@"
    ws.freeze_panes = "A2"
    info = wb.create_sheet("Instruções")
    for linha in (
        ["Coluna", "Obrigatória?", "O que colocar"],
        ["cpf", "sim", "CPF do usuário (vai como IdOrigem). Com ou sem pontuação."],
        ["sigla", "sim", "Login do usuário no SIP."],
        ["nome", "sim", "Nome completo."],
        ["id_orgao", "sim", "ID do órgão no SIP."],
        ["id_unidade", "sim", "ID da unidade no SIP."],
        ["id_perfil", "não", "Só preencha se o perfil for diferente do 'perfil padrão' informado no aplicativo."],
        ["sistema", "não", "Só preencha se o sistema for diferente do informado no aplicativo."],
        ["staoperacao", "não", "Só preencha se for diferente do informado no aplicativo."],
        [],
        ["Dica", "", "Para reprocessar, carregue o relatório gerado: as linhas CONCLUIDO são puladas."],
    ):
        info.append(linha)
    for cel in info[1]:
        cel.font = Font(bold=True)
    info.column_dimensions["A"].width = 14
    info.column_dimensions["B"].width = 14
    info.column_dimensions["C"].width = 90
    wb.save(destino)
    return Path(destino)

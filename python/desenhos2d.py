"""
desenhos2d.py - Gerador de desenhos 2D para SolidWorks que aprende com o acervo.

Comandos:
  python desenhos2d.py indexar  "C:\\Projetos\\Desenhos"          # lê o acervo existente
  python desenhos2d.py sugerir  "C:\\Modelos\\obturador_dn150.SLDPRT"  # mostra os desenhos mais parecidos
  python desenhos2d.py gerar    "C:\\Modelos\\obturador_dn150.SLDPRT"  # gera o rascunho do desenho
  python desenhos2d.py aprender "C:\\Modelos\\obturador_dn150.SLDDRW"  # depois da revisão do projetista

Requisitos: Windows, SolidWorks instalado, Python 3.9+ e "pip install pywin32".
"""
import argparse
import datetime
import json
import math
import shutil
import sys
from pathlib import Path

try:
    import pythoncom
    import win32com.client
    from win32com.client import VARIANT
except ImportError:
    sys.exit("Falta o pywin32. Rode:  pip install pywin32")

BASE = Path(__file__).resolve().parent
ACERVO = BASE / "acervo.json"          # desenhos conhecidos + "assinatura" de cada peça
HISTORICO = BASE / "historico.json"    # o que o programa gerou e o que foi corrigido

# Constantes da API do SolidWorks
DOC_PART, DOC_ASSEMBLY, DOC_DRAWING = 1, 2, 3
OPEN_SILENT, OPEN_READONLY = 1, 2
SAVE_SILENT = 1

# Escalas normalizadas (numerador, denominador), da maior para a menor
ESCALAS = [(10, 1), (5, 1), (2, 1), (1, 1), (1, 2), (2, 5), (1, 5), (1, 10), (1, 20), (1, 50)]

# Itens da árvore de recursos que não dizem nada sobre a forma da peça
IGNORAR = {"OriginProfileFeature", "RefPlane", "RefAxis", "MaterialFolder", "ProfileFeature",
           "Attribute", "CommentsFolder", "DocsFolder", "DetailCabinet", "HistoryFolder",
           "SensorFolder", "FavoriteFolder", "SelectionSetFolder", "EqnFolder",
           "InkMarkupFolder", "EnvFolder", "LiveSectionFolder", "SurfaceBodyFolder",
           "SolidBodyFolder", "MateReferenceGroupFolder", "BlockFolder", "RefPoint",
           "CoordSys", "3DProfileFeature"}


# ----------------------------------------------------------------- utilidades COM
def chamar(obj, nome, *args):
    """Chama um MÉTODO da API (o pywin32 às vezes confunde método com propriedade)."""
    obj._FlagAsMethod(nome)
    return getattr(obj, nome)(*args)


def ref_int():
    return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)


def conectar():
    sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = True
    return sw


def abrir(sw, caminho, tipo, somente_leitura=True):
    err, warn = ref_int(), ref_int()
    opcoes = OPEN_SILENT | (OPEN_READONLY if somente_leitura else 0)
    doc = chamar(sw, "OpenDoc6", str(caminho), tipo, opcoes, "", err, warn)
    if doc is None:
        raise RuntimeError(f"Não consegui abrir {caminho} (código de erro {err.value})")
    return doc


def fechar(sw, doc):
    try:
        chamar(sw, "CloseDoc", chamar(doc, "GetPathName"))
    except Exception:
        pass


def tipo_do_arquivo(caminho):
    return DOC_ASSEMBLY if Path(caminho).suffix.lower() == ".sldasm" else DOC_PART


def carregar(arquivo, padrao):
    return json.loads(arquivo.read_text(encoding="utf-8")) if arquivo.exists() else padrao


def salvar(arquivo, dados):
    arquivo.write_text(json.dumps(dados, indent=2, ensure_ascii=False), encoding="utf-8")


# ----------------------------------------------------- 1) entender a peça 3D
def assinatura_modelo(sw, caminho):
    """Resumo numérico da peça: dimensões, volume, área e recursos usados."""
    tipo = tipo_do_arquivo(caminho)
    doc = abrir(sw, caminho, tipo)
    try:
        caixa = chamar(doc, "GetPartBox", True) if tipo == DOC_PART else chamar(doc, "GetBox", 0)
        dims = sorted(abs(caixa[i + 3] - caixa[i]) * 1000 for i in range(3))  # mm
        volume = area = 0.0
        try:
            mp = chamar(doc.Extension, "CreateMassProperty")
            volume, area = mp.Volume * 1e9, mp.SurfaceArea * 1e6  # mm³, mm²
        except Exception:
            pass
        recursos = {}
        feat = chamar(doc, "FirstFeature")
        while feat is not None:
            t = chamar(feat, "GetTypeName2")
            if t not in IGNORAR and not t.endswith("Folder"):
                recursos[t] = recursos.get(t, 0) + 1
            feat = chamar(feat, "GetNextFeature")
        return {"dims_mm": [round(d, 2) for d in dims], "volume_mm3": round(volume, 1),
                "area_mm2": round(area, 1), "recursos": recursos}
    finally:
        fechar(sw, doc)


# ----------------------------------------------------- 2) entender um desenho 2D
def contar_cotas(vista):
    total = soltas = 0
    dd = chamar(vista, "GetFirstDisplayDimension5")
    while dd is not None:
        total += 1
        try:
            ann = chamar(dd, "GetAnnotation")
            if ann is not None and chamar(ann, "IsDangling"):
                soltas += 1
        except Exception:
            pass
        dd = chamar(dd, "GetNext5")
    return total, soltas


def contar_notas(vista):
    n = 0
    nota = chamar(vista, "GetFirstNote")
    while nota is not None:
        n += 1
        nota = chamar(nota, "GetNext")
    return n


def ler_desenho_aberto(doc):
    folha = chamar(doc, "GetCurrentSheet")
    p = chamar(folha, "GetProperties2")
    info = {"folha": chamar(folha, "GetName"), "formato_papel": int(p[0]),
            "escala": [p[2], p[3]], "primeiro_diedro": bool(p[4]),
            "largura_mm": round(p[5] * 1000), "altura_mm": round(p[6] * 1000),
            "modelo": None, "vistas": [], "cotas": 0, "cotas_soltas": 0, "notas": 0}
    vista = chamar(doc, "GetFirstView")          # a primeira "vista" é a própria folha
    info["notas"] += contar_notas(vista)
    vista = chamar(vista, "GetNextView")
    while vista is not None:
        modelo = chamar(vista, "GetReferencedModelName")
        if modelo and not info["modelo"]:
            info["modelo"] = modelo
        cotas, soltas = contar_cotas(vista)
        info["vistas"].append({"nome": chamar(vista, "GetName2"), "tipo": int(vista.Type),
                               "escala": list(vista.ScaleRatio), "cotas": cotas,
                               "cotas_soltas": soltas})
        info["cotas"] += cotas
        info["cotas_soltas"] += soltas
        info["notas"] += contar_notas(vista)
        vista = chamar(vista, "GetNextView")
    return info


def ler_desenho(sw, caminho):
    doc = abrir(sw, caminho, DOC_DRAWING)
    try:
        return ler_desenho_aberto(doc)
    finally:
        fechar(sw, doc)


def localizar_modelo(caminho_salvo, pasta_desenho):
    """O caminho gravado no desenho pode estar desatualizado; tenta achar pelo nome."""
    if caminho_salvo and Path(caminho_salvo).exists():
        return Path(caminho_salvo)
    if caminho_salvo:
        nome = Path(caminho_salvo).name
        for candidato in [pasta_desenho / nome, *pasta_desenho.rglob(nome)]:
            if candidato.exists():
                return candidato
    return None


# ----------------------------------------------------- 3) comparar peças
def distancia(a, b):
    geo = sum(abs(math.log((x + 1) / (y + 1))) for x, y in zip(a["dims_mm"], b["dims_mm"])) / 3
    vol = abs(math.log((a["volume_mm3"] + 1) / (b["volume_mm3"] + 1)))
    tipos = set(a["recursos"]) | set(b["recursos"])
    dif = sum(abs(a["recursos"].get(t, 0) - b["recursos"].get(t, 0)) for t in tipos)
    tot = sum(a["recursos"].values()) + sum(b["recursos"].values()) + 1
    return 1.0 * geo + 0.5 * vol + 1.5 * (dif / tot)


def ranking(assinatura, acervo, n=5):
    lista = []
    for item in acervo:
        d = distancia(assinatura, item["assinatura"])
        if item.get("revisado"):
            d -= 0.05            # desenhos já corrigidos pelo projetista valem um pouco mais
        lista.append((max(d, 0), item))
    lista.sort(key=lambda x: x[0])
    return [(round(100 * math.exp(-d)), item) for d, item in lista[:n]]


def diferencas(nova, ref):
    """O que mudou entre a peça nova e a de referência."""
    novidades, a_menos = [], []
    for t in set(nova["recursos"]) | set(ref["recursos"]):
        n, r = nova["recursos"].get(t, 0), ref["recursos"].get(t, 0)
        if n > r:
            novidades.append((t, n - r))
        elif r > n:
            a_menos.append((t, r - n))
    fator = max(nova["dims_mm"]) / max(max(ref["dims_mm"]), 1e-6)
    return novidades, a_menos, fator


def escala_ideal(escala_ref, fator):
    """Mantém o desenho com o mesmo tamanho no papel quando a peça cresce ou encolhe."""
    alvo = (escala_ref[0] / escala_ref[1]) / fator
    for num, den in ESCALAS:
        if num / den <= alvo * 1.001:
            return num, den
    return ESCALAS[-1]


def resolvidos_antes(tipo_recurso, historico):
    return [h["desenho"] for h in historico
            if h.get("revisado") and tipo_recurso in h.get("novidades_tipos", [])]


# ----------------------------------------------------- comandos
def cmd_indexar(sw, pasta):
    pasta = Path(pasta)
    acervo = {i["desenho"]: i for i in carregar(ACERVO, [])}
    arquivos = list(pasta.rglob("*.SLDDRW")) + list(pasta.rglob("*.slddrw"))
    arquivos = sorted(set(arquivos))
    print(f"{len(arquivos)} desenhos encontrados em {pasta}")
    for i, arq in enumerate(arquivos, 1):
        try:
            info = ler_desenho(sw, arq)
            modelo = localizar_modelo(info["modelo"], arq.parent)
            if modelo is None:
                print(f"[{i}] {arq.name}: modelo 3D não encontrado, pulei")
                continue
            acervo[str(arq)] = {"desenho": str(arq), "modelo": str(modelo),
                                "modelo_no_desenho": info["modelo"],
                                "assinatura": assinatura_modelo(sw, modelo),
                                "desenho_info": info, "revisado": False,
                                "data": datetime.date.today().isoformat()}
            print(f"[{i}] {arq.name}: ok ({len(info['vistas'])} vistas, {info['cotas']} cotas)")
        except Exception as e:
            print(f"[{i}] {arq.name}: erro - {e}")
        if i % 20 == 0:
            salvar(ACERVO, list(acervo.values()))
    salvar(ACERVO, list(acervo.values()))
    print(f"Acervo com {len(acervo)} desenhos salvo em {ACERVO}")


def cmd_sugerir(sw, modelo):
    acervo = carregar(ACERVO, [])
    if not acervo:
        sys.exit("Acervo vazio. Rode primeiro: python desenhos2d.py indexar <pasta>")
    sig = assinatura_modelo(sw, modelo)
    for sim, item in ranking(sig, acervo):
        print(f"{sim:3d}%  {Path(item['desenho']).name}" + ("  (revisado)" if item.get("revisado") else ""))
    return sig


def cmd_gerar(sw, modelo):
    modelo = Path(modelo).resolve()
    acervo, historico = carregar(ACERVO, []), carregar(HISTORICO, [])
    if not acervo:
        sys.exit("Acervo vazio. Rode primeiro: python desenhos2d.py indexar <pasta>")

    sig = assinatura_modelo(sw, modelo)
    sim, ref = ranking(sig, acervo, n=1)[0]
    print(f"Referência: {Path(ref['desenho']).name} ({sim}% parecido)")

    destino = modelo.with_suffix(".SLDDRW")
    if destino.exists():
        destino = modelo.with_name(modelo.stem + "_auto.SLDDRW")
    shutil.copy2(ref["desenho"], destino)

    # Troca o modelo referenciado pela peça nova (com os documentos fechados)
    antigo = ref.get("modelo_no_desenho") or ref["modelo"]
    if not chamar(sw, "ReplaceReferencedDocument", str(destino), antigo, str(modelo)):
        print("Aviso: o SolidWorks não confirmou a troca de referência; confira o desenho.")

    novidades, a_menos, fator = diferencas(sig, ref["assinatura"])
    pendencias, ajustes = [], []

    doc = abrir(sw, destino, DOC_DRAWING, somente_leitura=False)
    try:
        chamar(doc, "ForceRebuild3", False)
        folha = chamar(doc, "GetCurrentSheet")
        p = chamar(folha, "GetProperties2")

        # Mudou, mas sabe lidar: escala
        esc_ref = ref["desenho_info"]["escala"]
        if fator > 1.15 or fator < 0.6:
            num, den = escala_ideal(esc_ref, fator)
            try:
                chamar(folha, "SetScale", float(num), float(den), bool(p[4]), False)
                chamar(doc, "ForceRebuild3", False)
                ajustes.append(f"Escala da folha alterada de {esc_ref[0]:g}:{esc_ref[1]:g} "
                               f"para {num}:{den} (peça {fator:.2f}x o tamanho da referência)")
            except Exception:
                pendencias.append(f"Peça {fator:.2f}x o tamanho da referência: "
                                  f"use escala {num}:{den}")

        # Lê o resultado para achar cotas soltas
        info = ler_desenho_aberto(doc)
        for v in info["vistas"]:
            if v["cotas_soltas"]:
                pendencias.append(f"Vista '{v['nome']}': {v['cotas_soltas']} cota(s) solta(s) "
                                  f"(a geometria mudou; refazer ou apagar)")

        # Mudou e é novidade: avisa, não inventa
        for tipo, qtd in novidades:
            msg = f"Recurso novo '{tipo}' (+{qtd}) que a referência não tinha: falta vista/cota"
            exemplos = resolvidos_antes(tipo, historico)
            if exemplos:
                msg += f". Já foi resolvido em: {Path(exemplos[-1]).name}"
            pendencias.append(msg)
        for tipo, qtd in a_menos:
            pendencias.append(f"Recurso '{tipo}' (-{qtd}) existia na referência e sumiu: "
                              f"confira se sobrou cota ou nota sobre ele")

        # Nota de pendências dentro do próprio desenho
        if pendencias:
            try:
                texto = "PENDÊNCIAS (gerado automaticamente - apagar após revisar):\n" + \
                        "\n".join(f"- {x}" for x in pendencias)
                nota = chamar(doc, "InsertNote", texto)
                if nota is not None:
                    chamar(chamar(nota, "GetAnnotation"), "SetPosition2", 0.02, p[6] - 0.02, 0.0)
            except Exception:
                pass

        err, warn = ref_int(), ref_int()
        chamar(doc, "Save3", SAVE_SILENT, err, warn)
    finally:
        fechar(sw, doc)

    relatorio = destino.with_suffix(".pendencias.txt")
    relatorio.write_text(
        f"Desenho: {destino.name}\nReferência: {ref['desenho']} ({sim}%)\n\n"
        "AJUSTES FEITOS:\n" + "".join(f"- {a}\n" for a in ajustes or ["nenhum"]) +
        "\nPENDÊNCIAS:\n" + "".join(f"- {x}\n" for x in pendencias or ["nenhuma"]),
        encoding="utf-8")

    historico.append({"desenho": str(destino), "modelo": str(modelo),
                      "referencia": ref["desenho"], "similaridade": sim,
                      "gerado": info, "ajustes": ajustes, "pendencias": pendencias,
                      "novidades_tipos": [t for t, _ in novidades], "revisado": False,
                      "data": datetime.datetime.now().isoformat(timespec="minutes")})
    salvar(HISTORICO, historico)
    print(f"\nDesenho gerado: {destino}")
    print(f"{len(ajustes)} ajuste(s) automático(s), {len(pendencias)} pendência(s). "
          f"Detalhes em {relatorio.name}")


def cmd_aprender(sw, desenho):
    desenho = Path(desenho).resolve()
    historico, acervo = carregar(HISTORICO, []), carregar(ACERVO, [])
    info = ler_desenho(sw, desenho)
    modelo = localizar_modelo(info["modelo"], desenho.parent)
    if modelo is None:
        sys.exit("Não achei o modelo 3D deste desenho.")

    entrada = next((h for h in reversed(historico) if Path(h["desenho"]) == desenho), None)
    if entrada:
        g = entrada["gerado"]
        correcoes = []
        if info["escala"] != g["escala"]:
            correcoes.append(f"escala {g['escala'][0]:g}:{g['escala'][1]:g} -> "
                             f"{info['escala'][0]:g}:{info['escala'][1]:g}")
        if len(info["vistas"]) != len(g["vistas"]):
            correcoes.append(f"vistas {len(g['vistas'])} -> {len(info['vistas'])}")
        if info["cotas"] != g["cotas"]:
            correcoes.append(f"cotas {g['cotas']} -> {info['cotas']}")
        if info["formato_papel"] != g["formato_papel"]:
            correcoes.append("formato de folha alterado")
        entrada.update({"revisado": True, "correcoes": correcoes, "final": info})
        salvar(HISTORICO, historico)
        print("Correções do projetista:", "; ".join(correcoes) or "nenhuma")
    if info["cotas_soltas"]:
        print(f"Atenção: ainda há {info['cotas_soltas']} cota(s) solta(s). "
              f"Vou aprender mesmo assim, mas o ideal é limpar antes.")

    acervo = [i for i in acervo if Path(i["desenho"]) != desenho]
    acervo.append({"desenho": str(desenho), "modelo": str(modelo),
                   "modelo_no_desenho": info["modelo"],
                   "assinatura": assinatura_modelo(sw, modelo), "desenho_info": info,
                   "revisado": True, "data": datetime.date.today().isoformat()})
    salvar(ACERVO, acervo)
    print(f"{desenho.name} entrou no acervo como exemplo revisado.")


def main():
    ap = argparse.ArgumentParser(description="Gerador de desenhos 2D para SolidWorks")
    ap.add_argument("comando", choices=["indexar", "sugerir", "gerar", "aprender"])
    ap.add_argument("caminho")
    a = ap.parse_args()
    sw = conectar()
    {"indexar": cmd_indexar, "sugerir": cmd_sugerir,
     "gerar": cmd_gerar, "aprender": cmd_aprender}[a.comando](sw, a.caminho)


if __name__ == "__main__":
    main()

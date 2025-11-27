import os
import xml.etree.ElementTree as ET
import pandas as pd

# Caminho da pasta com os XMLs
pasta_xml = r"C:\Users\renan.oliveira.GRUPOMAST\OneDrive - Grupo Mast\Área de Trabalho\XML_S2240"

# Lista para armazenar os dados
dados = []

# Função para extrair texto com segurança
def extrair_texto(elemento):
    return elemento.text if elemento is not None else ""

# Loop pelos arquivos XML
for arquivo in os.listdir(pasta_xml):
    if arquivo.endswith(".xml"):
        caminho = os.path.join(pasta_xml, arquivo)
        try:
            tree = ET.parse(caminho)
            root = tree.getroot()

            # Detectar namespace automaticamente
            ns_uri = root.tag[root.tag.find("{")+1:root.tag.find("}")]
            ns = {'ns': ns_uri}

            # Dados principais
            cpf = extrair_texto(root.find('.//ns:cpfTrab', ns))
            matricula = extrair_texto(root.find('.//ns:matricula', ns))
            setor = extrair_texto(root.find('.//ns:dscSetor', ns))
            descricao = extrair_texto(root.find('.//ns:dscAtivDes', ns))
            cnpj = extrair_texto(root.find('.//ns:nrInsc', ns))
            inicio_condicao = extrair_texto(root.find('.//ns:dtIniCondicao', ns))

            # Id do evento (atributo)
            evt = root.find('.//ns:evtExpRisco', ns)
            id_evt = evt.attrib.get("Id") if evt is not None else ""

            # Encontrar todos os blocos <agNoc>
            agentes = root.findall('.//ns:agNoc', ns)
            if agentes:
                for ag in agentes:
                    cod_agente = extrair_texto(ag.find('ns:codAgNoc', ns))
                    dados.append({
                        "Arquivo": arquivo,
                        "IdEvento": id_evt,
                        "CPF": cpf,
                        "Matrícula": matricula,
                        "Setor": setor,
                        "Descrição Atividade": descricao,
                        "CNPJ": cnpj,
                        "Início Condição": inicio_condicao,
                        "Agente Nocivo": cod_agente
                    })
            else:
                dados.append({
                    "Arquivo": arquivo,
                    "IdEvento": id_evt,
                    "CPF": cpf,
                    "Matrícula": matricula,
                    "Setor": setor,
                    "Descrição Atividade": descricao,
                    "CNPJ": cnpj,
                    "Início Condição": inicio_condicao,
                    "Agente Nocivo": "Não informado"
                })

        except Exception as e:
            print(f"❌ Erro ao processar {arquivo}: {e}")

# Gerar planilha Excel
df = pd.DataFrame(dados)
df.to_excel("Analise_Agentes_Nocivos_Completa.xlsx", index=False)

print("✅ Análise concluída. Base 'Analise_Agentes_Nocivos.xlsx' gerada com sucesso!")
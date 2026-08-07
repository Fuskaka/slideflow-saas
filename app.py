import os
import uuid
import tempfile
import copy
from flask import Flask, render_template, request, send_file
import pandas as pd
from pptx import Presentation

app = Flask(__name__)

def carregar_dados_flexivel(caminho_arquivo):
    if caminho_arquivo.endswith('.csv'):
        return pd.read_csv(caminho_arquivo, sep=';', encoding='utf-8-sig')
    return pd.read_excel(caminho_arquivo)

def processar_text_frame_mantendo_estilo(tf, dados_linha, colunas):
    """
    Preserva todas as propriedades do TextFrame, parágrafos e runs originais.
    Efetua a troca de tags sem recriar elementos do zero.
    """
    for par in tf.paragraphs:
        texto_paragrafo = par.text
        
        # Verifica se alguma tag está presente no parágrafo
        tags_presentes = [col for col in colunas if f"{{{{{col}}}}}" in texto_paragrafo]
        
        if tags_presentes:
            # Caso haja tags, faz a substituição mantendo o texto unificado no primeiro run
            # para preservar a fonte/cor original do run de origem.
            texto_substituido = texto_paragrafo
            for col in colunas:
                tag = f"{{{{{col}}}}}"
                if tag in texto_substituido:
                    texto_substituido = texto_substituido.replace(tag, str(dados_linha[col]))
            
            if par.runs:
                # Mantém a formatação do 1º run e substitui seu texto
                par.runs[0].text = texto_substituido
                # Limpa o texto dos demais runs do parágrafo para não duplicar
                for r in par.runs[1:]:
                    r.text = ""
            else:
                # Caso não existam runs explícitos, atribui direto ao parágrafo
                par.text = texto_substituido

def substituir_nos_shapes(shapes, dados_linha, colunas):
    """Percorre recursivamente todas as formas do slide clonado"""
    for shape in shapes:
        # 1. Trata caixas de texto e formas geométricas com texto
        if shape.has_text_frame:
            processar_text_frame_mantendo_estilo(shape.text_frame, dados_linha, colunas)
            
        # 2. Trata tabelas
        elif shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    processar_text_frame_mantendo_estilo(cell.text_frame, dados_linha, colunas)
                    
        # 3. Trata grupos de formas (GroupShape)
        elif shape.shape_type == 6: # 6 representa MSO_SHAPE_TYPE.GROUP
            substituir_nos_shapes(shape.shapes, dados_linha, colunas)

def duplicar_slide(prs, slide_modelo):
    """
    Clona o slide no nível de elemento XML (Deep Copy).
    Isso garante preservação idêntica de margens, cores, posições, 
    estilos de tabela, imagens e formatos geométricos.
    """
    layout_modelo = slide_modelo.slide_layout
    novo_slide = prs.slides.add_slide(layout_modelo)
    
    # Remove formas padrão geradas pelo layout
    for sp in list(novo_slide.shapes):
        element = sp.element
        element.getparent().remove(element)
        
    # Copia o elemento XML spTree (árvore de formas) do slide original para o novo
    novo_spTree = novo_slide.shapes._spTree
    for child in slide_modelo.shapes._spTree:
        # Pula a tag de propriedades de árvore de formas para não duplicar cabeçalhos XML
        if child.tag.endswith('nvGrpSpPr') or child.tag.endswith('grpSpPr'):
            continue
        novo_spTree.append(copy.deepcopy(child))
        
    return novo_slide

def processar_ppt_completo(df, caminho_pptx, pasta_saida):
    prs = Presentation(caminho_pptx)
    slide_modelo = prs.slides[0]
    
    for _, dados_linha in df.iterrows():
        # 1. Clona o slide via cópia XML profunda
        novo_slide = duplicar_slide(prs, slide_modelo)
        
        # 2. Substitui as tags diretamente na estrutura de formas clonada
        substituir_nos_shapes(novo_slide.shapes, dados_linha, df.columns)

    # Remove o slide modelo original
    xml_slides = prs.slides._sldIdLst
    xml_slides.remove(xml_slides[0])
    
    output_path = os.path.join(pasta_saida, "resultado_final.pptx")
    prs.save(output_path)
    return output_path

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload():
    excel = request.files['excel']
    template = request.files['template']
    
    pasta_sessao = os.path.join(tempfile.gettempdir(), f"ppt_gen_{uuid.uuid4().hex}")
    os.makedirs(pasta_sessao, exist_ok=True)
    
    path_excel = os.path.join(pasta_sessao, excel.filename)
    path_template = os.path.join(pasta_sessao, template.filename)
    
    excel.save(path_excel)
    template.save(path_template)
    
    df = carregar_dados_flexivel(path_excel)
    resultado = processar_ppt_completo(df, path_template, pasta_sessao)
    
    return send_file(resultado, as_attachment=True, download_name="apresentacao_gerada.pptx")

if __name__ == '__main__':
    app.run(debug=True)
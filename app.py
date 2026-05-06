import os
import shutil
from flask import Flask, render_template, request, send_file
import pandas as pd
from pptx import Presentation

app = Flask(__name__)
UPLOAD_FOLDER = 'uploads'

# Garante que a pasta de uploads exista e esteja limpa ao iniciar
if os.path.exists(UPLOAD_FOLDER):
    shutil.rmtree(UPLOAD_FOLDER)
os.makedirs(UPLOAD_FOLDER)

def carregar_dados_flexivel(caminho_arquivo):
    if caminho_arquivo.endswith('.csv'):
        return pd.read_csv(caminho_arquivo, sep=';', encoding='utf-8-sig')
    return pd.read_excel(caminho_arquivo)

def processar_ppt_completo(df, caminho_pptx):
    prs = Presentation(caminho_pptx)
    slide_modelo = prs.slides[0]
    layout_modelo = slide_modelo.slide_layout
    
    for _, dados_linha in df.iterrows():
        # 1. Cria o slide e REMOVE os placeholders padrão
        novo_slide = prs.slides.add_slide(layout_modelo)
        for ph in novo_slide.shapes:
            sp = ph.element
            sp.getparent().remove(sp)

        # 2. Loop de clonagem com preservação de estilo
        for shape in slide_modelo.shapes:
            if shape.has_text_frame:
                # Clona caixa de texto
                new_shape = novo_slide.shapes.add_textbox(shape.left, shape.top, shape.width, shape.height)
                clonar_text_frame(shape.text_frame, new_shape.text_frame, dados_linha, df.columns)
                
            elif shape.has_table:
                # Clona tabela mantendo dimensões
                st = shape.table
                new_table_shape = novo_slide.shapes.add_table(len(st.rows), len(st.columns), 
                                                            shape.left, shape.top, shape.width, shape.height)
                new_table = new_table_shape.table
                # Copia estilo da tabela original se possível (opcional)
                for r in range(len(st.rows)):
                    for c in range(len(st.columns)):
                        clonar_text_frame(st.rows[r].cells[c].text_frame, new_table.rows[r].cells[c].text_frame, dados_linha, df.columns)

    # Remove o primeiro slide modelo
    xml_slides = prs.slides._sldIdLst
    xml_slides.remove(xml_slides[0])
    
    output_path = os.path.join(UPLOAD_FOLDER, "resultado_final.pptx")
    prs.save(output_path)
    return output_path

def clonar_text_frame(origem_tf, destino_tf, dados_linha, colunas):
    destino_tf.clear()
    
    for par_origem in origem_tf.paragraphs:
        par_destino = destino_tf.add_paragraph()
        par_destino.alignment = par_origem.alignment
        
        for run_origem in par_origem.runs:
            texto_final = run_origem.text
            for col in colunas:
                tag = f"{{{{{col}}}}}"
                if tag in texto_final:
                    texto_final = texto_final.replace(tag, str(dados_linha[col]))
            
            run_destino = par_destino.add_run()
            run_destino.text = texto_final
            
            # CLONAGEM DE FONTE SEGURA
            if run_origem.font:
                run_destino.font.name = run_origem.font.name
                run_destino.font.size = run_origem.font.size
                run_destino.font.bold = run_origem.font.bold
                run_destino.font.italic = run_origem.font.italic
                
                # TRATAMENTO DE COR SEGURO (Resolve o ValueError)
                try:
                    if run_origem.font.color and run_origem.font.color.type == 1: # 1 é o código para RGBColor
                        run_destino.font.color.rgb = run_origem.font.color.rgb
                except:
                    # Se der qualquer erro na cor, ele apenas pula e usa a cor padrão do slide
                    pass

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload():
    excel = request.files['excel']
    template = request.files['template']
    
    path_excel = os.path.join(UPLOAD_FOLDER, excel.filename)
    path_template = os.path.join(UPLOAD_FOLDER, template.filename)
    
    excel.save(path_excel)
    template.save(path_template)
    
    df = carregar_dados_flexivel(path_excel)
    resultado = processar_ppt_completo(df, path_template)
    
    return send_file(resultado, as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True)
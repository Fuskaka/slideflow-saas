import pandas as pd
from pptx import Presentation

def gerar_slide_por_linha(caminho_excel, caminho_pptx, index_linha):
    # 1. Carrega os dados
    df = pd.read_excel(caminho_excel)
    
    # 2. Extrai a linha específica (ex: a linha que o usuário escolheu na interface)
    dados_linha = df.iloc[index_linha]
    
    # 3. Abre o template de PowerPoint
    prs = Presentation(caminho_pptx)
    
    # 4. Lógica de Substituição (Exemplo simples)
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        # Se encontrar {{NOME}} no slide, substitui pelo valor da coluna 'Nome'
                        if '{{NOME}}' in run.text:
                            run.text = run.text.replace('{{NOME}}', str(dados_linha['Nome']))
    
    # 5. Salva o resultado
    prs.save('relatorio_final.pptx')

if __name__ == "__main__":
    # Roda a função para a primeira linha de dados (index 0)
    gerar_slide_por_linha('dados.xlsx', 'template.pptx', 0)
    print("Sucesso! O arquivo relatorio_final.pptx foi gerado.")
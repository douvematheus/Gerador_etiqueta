from barcode import EAN13
from barcode.writer import ImageWriter

# Script auxiliar para testar a biblioteca de código de barras isoladamente
# Útil para validar se a instalação do python-barcode está funcionando corretamente

# Código EAN-13 para teste (Pode usar 12 dígitos que a lib calcula o verificador)
codigo_teste = "789123456789" 

try:
    print(f"Gerando código de barras para: {codigo_teste}...")
    
    # Cria o objeto barcode usando o writer de Imagem (requer Pillow)
    codigo_barras = EAN13(codigo_teste, writer=ImageWriter())
    
    # Salva o arquivo (a extensão .png é adicionada automaticamente)
    nome_arquivo = "teste_barcode_saida"
    codigo_barras.save(nome_arquivo)
    
    print(f"Sucesso! Imagem salva como '{nome_arquivo}.png'")

except Exception as e:
    print(f"Erro ao gerar código: {e}")
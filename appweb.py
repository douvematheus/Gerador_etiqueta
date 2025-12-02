from flask import Flask, render_template, request, send_file
import os
import gerador_etiquetas3

app = Flask(__name__)

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        # Coleta os dados do formulário
        dados = {
            "id": request.form.get("id"),
            "nome": request.form.get("nome"),
            "barcode": request.form.get("barcode"),
            "porcoes_embalagem": request.form.get("porcoes_embalagem"),
            "porcao_text": request.form.get("porcao_text"),
            "energetico_100": request.form.get("energetico_100"),
            "energetico_15": request.form.get("energetico_15"),
            "energetico_vd": request.form.get("energetico_vd"),
            "carbo_100": request.form.get("carbo_100"),
            "carbo_15": request.form.get("carbo_15"),
            "carbo_vd": request.form.get("carbo_vd"),
            "acucar_total_100": request.form.get("acucar_total_100"),
            "acucar_total_15": request.form.get("acucar_total_15"),
            "acucar_total_vd": request.form.get("acucar_total_vd"),
            "acucar_adicionado_100": request.form.get("acucar_adicionado_100"),
            "acucar_adicionado_15": request.form.get("acucar_adicionado_15"),
            "acucar_adicionado_vd": request.form.get("acucar_adicionado_vd"),
            "proteina_100": request.form.get("proteina_100"),
            "proteina_15": request.form.get("proteina_15"),
            "proteina_vd": request.form.get("proteina_vd"),
            "gord_total_100": request.form.get("gord_total_100"),
            "gord_total_15": request.form.get("gord_total_15"),
            "gord_total_vd": request.form.get("gord_total_vd"),
            "gord_saturadas_100": request.form.get("gord_saturadas_100"),
            "gord_saturadas_15": request.form.get("gord_saturadas_15"),
            "gord_saturadas_vd": request.form.get("gord_saturadas_vd"),
            "gord_trans_100": request.form.get("gord_trans_100"),
            "gord_trans_15": request.form.get("gord_trans_15"),
            "gord_trans_vd": request.form.get("gord_trans_vd"),
            "fibra_100": request.form.get("fibra_100"),
            "fibra_15": request.form.get("fibra_15"),
            "sodio_100": request.form.get("sodio_100"),
            "sodio_15": request.form.get("sodio_15"),
            "ingredientes": request.form.get("ingredientes"),
            "alergicos": request.form.get("alergicos"),
            "indicacao_uso": request.form.get("indicacao_uso"),
            "modo_conservacao": request.form.get("modo_conservacao"),
            "apos_aberto": request.form.get("apos_aberto"),
            "sac": request.form.get("sac"),
            "cnpj": request.form.get("cnpj"),
            "company_name": request.form.get("company_name"),
            "vd_disclaimer": request.form.get("vd_disclaimer")
        }

        # Gera o arquivo
        arquivo = gerador_etiquetas3.create_nutritional_label_doc(dados)
        
        # --- A CORREÇÃO ESTÁ AQUI EMBAIXO ---
        return send_file(
            arquivo, 
            as_attachment=True, 
            download_name=os.path.basename(arquivo)
        )

    return render_template('index.html')

if __name__ == '__main__':
    app.run(debug=True)
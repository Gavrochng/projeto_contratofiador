from flask import Flask, render_template, request, send_file
from docx import Document
import io
import datetime
import re

app = Flask(__name__)

def sanitizar_nome_para_arquivo(nome: str) -> str:
    if not nome:
        return "locador"
    # Remove acentos simples e caracteres não alfanuméricos (exceto _ e -)
    nome = nome.strip()
    # Substitui espaços por underscore
    nome = nome.replace(" ", "_")
    # Remove tudo que não for letra, número, underscore ou hífen
    nome = re.sub(r"[^\w\-]", "", nome)
    return nome or "locador"

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/gerar', methods=['POST'])
def gerar():
    # Função para substituir campos nos parágrafos mantendo formatação,
    # mesmo se o placeholder estiver dividido em vários runs.
    def substituir_campos(paragrafos, campos):
        for paragrafo in paragrafos:
            original = ''.join(run.text for run in paragrafo.runs)
            modificado = original
            for chave, valor in campos.items():
                if chave in modificado:
                    modificado = modificado.replace(chave, valor if valor is not None else '')

            if modificado != original:
                # Apaga todos os runs e insere um único com o texto final
                for run in paragrafo.runs:
                    run.text = ''
                if paragrafo.runs:
                    paragrafo.runs[0].text = modificado
                else:
                    paragrafo.add_run(modificado)

    # --- coleta de dados do formulário ---
    nome = request.form.get('nome')
    estadocivil = request.form.get('estadocivil')
    profissao = request.form.get('profissao')
    rg = request.form.get('rg')
    cpf = request.form.get('cpf')
    rua = request.form.get('rua')
    numero = request.form.get('numero')
    bairro = request.form.get('bairro')
    cep = request.form.get('cep')
    cidade = request.form.get('cidade')

    nome2 = request.form.get('nome2')
    estadocivil2 = request.form.get('estadocivil2')
    profissao2 = request.form.get('profissao2')
    rg2 = request.form.get('rg2')
    cpf2 = request.form.get('cpf2')
    rua2 = request.form.get('rua2')
    numero2 = request.form.get('numero2')
    bairro2 = request.form.get('bairro2')
    cep2 = request.form.get('cep2')
    cidade2 = request.form.get('cidade2')

    rualocacao = request.form.get('rualocacao')
    numerolocacao = request.form.get('numerolocacao')
    bairrolocacao = request.form.get('bairrolocacao')
    ceplocacao = request.form.get('ceplocacao')
    cidadelocacao = request.form.get('cidadelocacao')

    nome3 = request.form.get('nome3')
    estadocivil3 = request.form.get('estadocivil3')
    profissao3 = request.form.get('profissao3')
    rg3 = request.form.get('rg3')
    cpf3 = request.form.get('cpf3')
    rua3 = request.form.get('rua3')
    numero3 = request.form.get('numero3')
    bairro3 = request.form.get('bairro3')
    cep3 = request.form.get('cep3')
    cidade3 = request.form.get('cidade3')

    preco = request.form.get('preco')
    precoextenso = request.form.get('precoextenso')
    diadopagamento = request.form.get('diadopagamento')

    niciodalocacao = request.form.get('niciodalocacao')
    duracaolocacao = request.form.get('duracaolocacao')
    duracaoextenso = request.form.get('duracaoextenso')
    fimdalocacao = request.form.get('fimdalocacao')

    cidadeassinatura = request.form.get('cidadeassinatura')
    dataassinatura = request.form.get('dataassinatura')

    campos = {
        '{{nome}}': nome,
        '{{estadocivil}}': estadocivil,
        '{{profissao}}': profissao,
        '{{rg}}': rg,
        '{{cpf}}': cpf,
        '{{rua}}': rua,
        '{{numero}}': numero,
        '{{bairro}}': bairro,
        '{{cep}}': cep,
        '{{cidade}}': cidade,

        '{{nome2}}': nome2,
        '{{estadocivil2}}': estadocivil2,
        '{{profissao2}}': profissao2,
        '{{rg2}}': rg2,
        '{{cpf2}}': cpf2,
        '{{rua2}}': rua2,
        '{{numero2}}': numero2,
        '{{bairro2}}': bairro2,
        '{{cep2}}': cep2,
        '{{cidade2}}': cidade2,

        '{{rualocacao}}': rualocacao,
        '{{numerolocacao}}': numerolocacao,
        '{{bairrolocacao}}': bairrolocacao,
        '{{ceplocacao}}': ceplocacao,
        '{{cidadelocacao}}': cidadelocacao,

        '{{nome3}}': nome3,
        '{{estadocivil3}}': estadocivil3,
        '{{profissao3}}': profissao3,
        '{{rg3}}': rg3,
        '{{cpf3}}': cpf3,
        '{{rua3}}': rua3,
        '{{numero3}}': numero3,
        '{{bairro3}}': bairro3,
        '{{cep3}}': cep3,
        '{{cidade3}}': cidade3,

        '{{preco}}': preco,
        '{{precoextenso}}': precoextenso,
        '{{diadopagamento}}': diadopagamento,

        '{{niciodalocacao}}': niciodalocacao,
        '{{duracaolocacao}}': duracaolocacao,
        '{{duracaoextenso}}': duracaoextenso,
        '{{fimdalocacao}}': fimdalocacao,

        '{{cidadeassinatura}}': cidadeassinatura,
        '{{dataassinatura}}': dataassinatura,
    }

    # Abre o modelo
    doc = Document('contratodelocaçãodeimovelparafinsresidenciaiscomfiador.docx')

    # Substitui nos parágrafos principais
    substituir_campos(doc.paragraphs, campos)

    # Substitui dentro das tabelas
    for tabela in doc.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                substituir_campos(celula.paragraphs, campos)

    # Substitui em cabeçalhos e rodapés (se houver)
    for section in doc.sections:
        substituir_campos(section.header.paragraphs, campos)
        substituir_campos(section.footer.paragraphs, campos)

    # Gera o arquivo em memória
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    # Monta nome com sanitização do nome do locador
    nome_sanitizado = (nome)
    filename = f'Contrato de Locação de Imovel para Fins Residenciais com Fiador - {nome_sanitizado}.docx'

    return send_file(buffer, as_attachment=True, download_name=filename)

if __name__ == '__main__':
    app.run(debug=True)

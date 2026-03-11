from flask_wtf import FlaskForm
from wtforms import StringField, TextAreaField, SubmitField
from wtforms.validators import DataRequired, Optional

class AvaliacaoForm(FlaskForm):
    # Sinais Vitais
    pa = StringField("PA", validators=[Optional()])
    fc = StringField("FC", validators=[Optional()])
    spo2 = StringField("SpO₂", validators=[Optional()])

    # Histórico
    apresentacao = TextAreaField("Apresentação", validators=[Optional()])
    hda = TextAreaField("História da Doença Atual", validators=[Optional()])
    hpp = TextAreaField("História Pregressa", validators=[Optional()])
    cp = TextAreaField("Queixa Principal", validators=[Optional()])
    medicamentos_exames = TextAreaField("Medicamentos/Exames", validators=[Optional()])
    tratamentos_previos = TextAreaField("Tratamentos Prévios", validators=[Optional()])

    # Exame físico
    postura = TextAreaField("Postura", validators=[Optional()])
    edema = TextAreaField("Edema", validators=[Optional()])
    marcha = TextAreaField("Marcha", validators=[Optional()])
    simetria = TextAreaField("Simetria", validators=[Optional()])
    palpacao = TextAreaField("Palpação", validators=[Optional()])
    tonus = TextAreaField("Tônus", validators=[Optional()])
    crepitacao = TextAreaField("Crepitação", validators=[Optional()])

    # Força Muscular
    forca_mmss = StringField("Membros Superiores", validators=[Optional()])
    forca_mmii = StringField("Membros Inferiores", validators=[Optional()])
    forca_tronco = StringField("Tronco", validators=[Optional()])
    forca_outros = StringField("Outros", validators=[Optional()])

    # Testes e Diagnóstico
    testes_especiais = TextAreaField("Testes Especiais", validators=[Optional()])
    resultados_testes = TextAreaField("Resultados dos Testes", validators=[Optional()])
    diagnostico = TextAreaField("Diagnóstico", validators=[Optional()])
    plano_tratamento = TextAreaField("Plano de Tratamento", validators=[Optional()])
    observacoes = TextAreaField("Observações", validators=[Optional()])

    submit = SubmitField("Salvar Avaliação")

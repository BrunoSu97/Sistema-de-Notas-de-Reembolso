from flask_wtf import FlaskForm
from wtforms import SelectField, SubmitField, IntegerField
from wtforms.validators import NumberRange, Optional
from datetime import datetime

class DataForm(FlaskForm):
    mes = SelectField('Mes', choices=[
        ('1', 'Janeiro'),
        ('2', 'Fevereiro'),
        ('3', 'Marco'),
        ('4', 'Abril'),
        ('5', 'Maio'),
        ('6', 'Junho'),
        ('7', 'Julho'),
        ('8', 'Agosto'),
        ('9', 'Setembro'),
        ('10', 'Outubro'),
        ('11', 'Novembro'),
        ('12', 'Dezembro')
    ])

    ano = SelectField('Ano', choices=[
        (str(year), str(year))
        for year in range(datetime.now().year - 2, datetime.now().year + 1)
    ])

    dia_final = IntegerField(
        'Dia Final (opcional)',
        validators=[Optional(), NumberRange(min=1, max=31)],
        default=None
    )

    submit = SubmitField('Extrair Dados')

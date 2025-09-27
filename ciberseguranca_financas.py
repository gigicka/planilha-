import pandas as pd

# Dados mensais
meses = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro']
receita_total_mensal = [1200000]*12
custo_mensal = [366750]*12
lucro_mensal = [1200000-366750]*12

# Receita por fonte mensal
fontes = ['Monitoramento SOC','Serviços premium IA','Consultorias pontuais','Infraestrutura segura','Licenciamento/ APIs','Treinamentos','Outros']
percentuais = [0.35,0.20,0.15,0.10,0.10,0.05,0.05]
receita_fontes_mensal = [1200000*p for p in percentuais]

# Planilha mensal
df_mensal = pd.DataFrame({
    'Mês': meses,
    'Receita Total (R$)': receita_total_mensal,
    'Custo Total (R$)': custo_mensal,
    'Lucro (R$)': lucro_mensal
})

# Receita detalhada por fonte (mesma para todos os meses)
df_fontes_mensal = pd.DataFrame({
    'Fonte de Receita': fontes,
    'Percentual': percentuais,
    'Receita Mensal (R$)': receita_fontes_mensal
})

# Dados anuais
receita_anual = sum(receita_total_mensal)
custo_anual = sum(custo_mensal)
lucro_anual = receita_anual - custo_anual

df_anual = pd.DataFrame({
    'Indicador': ['Receita Total Anual','Custo Total Anual','Lucro Anual'],
    'Valor (R$)': [receita_anual,custo_anual,lucro_anual]
})

# Criar arquivo Excel com abas
with pd.ExcelWriter('/mnt/data/Financeiro_Ciberseguranca.xlsx') as writer:
    df_mensal.to_excel(writer, sheet_name='Mensal', index=False)
    df_fontes_mensal.to_excel(writer, sheet_name='Fontes de Receita', index=False)
    df_anual.to_excel(writer, sheet_name='Anual', index=False)

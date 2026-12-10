import argparse
from pathlib import Path
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def gerar(entrada, destino):
    entrada, destino = Path(entrada), Path(destino)
    df = pd.read_csv(entrada) if entrada.suffix.lower() == '.csv' else pd.read_excel(entrada)
    cols = ['data','produto','quantidade','preco_unitario','custo_unitario']
    if not set(cols).issubset(df.columns) or df.empty:
        raise ValueError('Planilha vazia ou colunas obrigatórias ausentes: '+', '.join(cols))
    df = df[cols].copy()
    df['data'] = pd.to_datetime(df['data'], errors='raise')
    if df['data'].isna().any() or df['produto'].isna().any():
        raise ValueError('Data ou produto ausente.')
    for c in cols[2:]:
        df[c] = pd.to_numeric(df[c], errors='raise')
        if df[c].isna().any() or (~df[c].map(lambda x: abs(x) < float('inf'))).any() or (df[c]<0).any():
            raise ValueError('Valores inválidos em '+c)
    if (df.quantidade % 1 != 0).any(): raise ValueError('Quantidade deve ser inteira.')
    df['faturamento'] = (df.quantidade*df.preco_unitario).round(2)
    df['custo'] = (df.quantidade*df.custo_unitario).round(2)
    df['lucro_bruto'] = df.faturamento-df.custo
    df['mes'] = df.data.dt.strftime('%Y-%m')
    metricas = ['quantidade','faturamento','custo','lucro_bruto']
    mensal = df.groupby('mes')[metricas].sum().reset_index()
    produtos = df.groupby('produto')[metricas].sum().sort_values('quantidade',ascending=False).reset_index()
    resumo = pd.DataFrame({'indicador':metricas,'valor':[df[c].sum() for c in metricas]})
    destino.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(destino/'relatorio.xlsx', engine='openpyxl') as writer:
        for nome, tabela in [('Resumo',resumo),('Mensal',mensal),('Produtos',produtos),('Vendas',df)]:
            tabela.to_excel(writer,sheet_name=nome,index=False)
            ws=writer.sheets[nome]; ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
            for cell in ws[1]:
                cell.fill=PatternFill('solid',fgColor='17365D'); cell.font=Font(color='FFFFFF',bold=True)
            for i,col in enumerate(tabela.columns,1):
                ws.column_dimensions[get_column_letter(i)].width=max(16,min(42,len(str(col))+5))
                if col in ['faturamento','custo','lucro_bruto','preco_unitario','custo_unitario']:
                    for row in range(2,ws.max_row+1): ws.cell(row,i).number_format='"R$" #,##0.00'
            if nome=='Resumo':
                for row in range(3,6): ws.cell(row,2).number_format='"R$" #,##0.00'
    for tabela,x,y,titulo,arquivo in [(mensal,'mes','faturamento','Faturamento mensal (R$)','faturamento.png'),(produtos.head(10),'produto','quantidade','Produtos mais vendidos (unidades)','produtos.png')]:
        fig,ax=plt.subplots(figsize=(9,4.5)); ax.bar(tabela[x],tabela[y]); ax.set_title(titulo); ax.tick_params(axis='x',rotation=25); fig.tight_layout(); fig.savefig(destino/arquivo,dpi=150); plt.close(fig)
    return resumo


def interface():
    import tkinter as tk
    from tkinter import filedialog, messagebox
    root=tk.Tk(); root.title('Business Automation'); root.geometry('520x240')
    tk.Label(root,text='Business Automation',font=('Arial',22,'bold')).pack(pady=18)
    tk.Label(root,text='Selecione uma planilha CSV ou Excel para gerar relatórios.').pack()
    def executar():
        entrada=filedialog.askopenfilename(filetypes=[('Planilhas','*.csv *.xlsx')]);
        if not entrada: return
        destino=filedialog.askdirectory()
        if not destino: return
        try:
            gerar(entrada,destino); messagebox.showinfo('Concluído','Relatório e gráficos salvos em '+destino)
        except Exception as e: messagebox.showerror('Erro',str(e))
    tk.Button(root,text='Selecionar planilha e gerar relatório',command=executar,padx=12,pady=10).pack(pady=25)
    root.mainloop()

if __name__=='__main__':
    parser=argparse.ArgumentParser(); parser.add_argument('--entrada'); parser.add_argument('--saida',default='resultados'); args=parser.parse_args()
    if args.entrada: print(gerar(args.entrada,args.saida).to_string(index=False))
    else: interface()

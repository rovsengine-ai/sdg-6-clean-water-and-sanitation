import json,sys,os,io
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
import plotly.graph_objects as go
import pandas as pd
pd.set_option('display.width',250); pd.set_option('display.max_columns',40)
nb=json.load(open(sys.argv[1],encoding='utf-8'))
counter=[0]
def save_plt(*a,**k):
    counter[0]+=1; plt.savefig(f'fig{counter[0]:02d}.png',dpi=150,bbox_inches='tight'); plt.close('all')
plt.show=save_plt
def fshow(self,*a,**k):
    counter[0]+=1; self.write_image(f'fig{counter[0]:02d}.png',scale=2)
go.Figure.show=fshow
def display(x): print(x.to_string() if hasattr(x,'to_string') else x)
g={'display':display,'__name__':'__main__'}
for i,c in enumerate(nb['cells']):
    if c['cell_type']!='code': continue
    src=''.join(c['source'])
    if 'pypdf' in src and 'kagglehub' in src:
        src=src.replace('import pypdf\nimport kagglehub','').replace('for pkg in ["pypdf", "kagglehub"]','for pkg in []')
    if 'pdf_files' in src or 'extracted_presentation_text' in src: continue
    print(f'##### CELL {i}')
    exec(src,g)

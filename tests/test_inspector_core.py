import sys
import os; sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "extension", "python"))
from inspector_core import grouped_report, analyse

def C(formula=None,text="",value=0.0,type_=None,error=0):
    return {"formula":formula,"text":text,"value":value,
            "type":type_ or ("FORMULA" if formula else "VALUE"),"error":error}
cells={}
# Sales F2:F10, D10 text, H2 error
for r in range(2,11):
    cells[("Vendite",r-1,3)]=C(text=str(r),value=r)
    cells[("Vendite",r-1,4)]=C(text="10",value=10)
    f=f"=D{r}*E{r}" if r!=9 else "=D9*E9*1.22"
    cells[("Vendite",r-1,5)]=C(formula=f,text="100",value=100)
cells[("Vendite",9,3)]=C(text="15",type_="TEXT")
cells[("Vendite",1,7)]=C(formula="=1/0",text="#DIV/0!",error=502)
# Detail
for i,reg in enumerate(["Nord","Centro","Sud"]):
    r=4+i
    cells[("Dettaglio.2026",r-1,0)]=C(text=reg,type_="TEXT")
    cells[("Dettaglio.2026",r-1,1)]=C(formula=f"=SUMIF($Vendite.$B$2:$B$10;A{r};$Vendite.$F$2:$F$10)",text="1",value=1)
cells[("Dettaglio.2026",7,1)]=C(formula="=SUM(B4:B6)",text="3",value=3)
cells[("Dettaglio.2026",9,1)]=C(text="22%",value=0.22)
cells[("Dettaglio.2026",10,1)]=C(formula="=B8*(1+AliquotaIVA)",text="3.66",value=3.66)
# Defects
dif=[("='file:///tmp/archivio-inesistente.xlsx'#$Dati.A1","Err:540",540),
("=SUM(#REF!)","#REF!",522),("=NomeCheNonEsiste+1","#NAME?",525),
("=FUNZIONEINESISTENTE(1)","#NAME?",525),('="abc"*2',"#VALUE!",519),
("=NA()","#N/A",32767),("=B9+1","Err:522",522),("=B8+1","Err:522",522),
("=$Vendite.H2+1","#DIV/0!",502),("=IntervalloRotto+1","#REF!",522),
('=INDIRECT("Vendite.F2")',"100",0),("=OFFSET($Vendite.F2;0;0)","100",0),
("=Z100+1","1",0), (None,"2026-02-03",0),("=$Nascosto.A1","42",0),
("=SUM($Vendite.F:F)","900",0)]
for i,(f,t,e) in enumerate(dif):
    r=2+i
    cells[("Difetti",r-1,1)]=C(formula=f,text=t,value=0,error=e,
                               type_="TEXT" if f is None else None)
cells[("Nascosto",0,0)]=C(text="42",value=42)
for r,v in enumerate([10,20,30,40,50],20):
    cells[("Difetti",r-1,4)]=C(text=str(v),value=v)
cells[("Difetti",24,4)]=C(formula="=SUM(E20:E23)",text="100",value=100)
for r,v in enumerate([3,5,7,11,13],28):
    cells[("Difetti",r-1,6)]=C(text=str(v),value=v)
    cells[("Difetti",r-1,7)]=C(formula=f"=G{r}+G{r}",text=str(2*v),value=2*v)
cells[("Difetti",29,7)]=C(text="999",value=999)
named={"AliquotaIVA":"$'Dettaglio.2026'.$B$10","DatiVendite":"$Vendite.$A$1:$F$10",
"IntervalloInutilizzato":"$Vendite.$A$2:$A$3","IntervalloRotto":"#REF!"}
for line in grouped_report(cells,named,{"Nascosto"}):
    print(line["text"])

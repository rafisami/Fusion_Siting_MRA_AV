"""General fusion siting workbook generator and refresh engine.
Run Setup_Tool.bat once, then use Refresh results in Fusion_Siting_Tool.xlsm.
Method reference: Abdussami et al., A Novel Framework for Optimal Siting of
Fusion Power Plants (user-supplied paper). No case-study inputs are embedded.
"""
from __future__ import annotations
import argparse, json, math, sys, tempfile, zipfile, hashlib
from pathlib import Path
from datetime import datetime, timezone
ROOT=Path(__file__).resolve().parent
GROUPS={'SP':(0,5),'FP':(5,8),'RHM':(8,16),'CSF':(16,21)}
GROUP_NAMES=['State policies','Federal policies','Risk and hazard metrics','Connectivity and spatial factors']
LABELS=['Nuclear restrictions','Nuclear inclusive policies','Electricity price','Market regulation','Construction labor rate','Net electricity imports','Hydrogen demand','Federal incentives','Protected lands','Hazardous facilities','Fault line hazard','Landslide hazard','Earthquake suitability','100-year flood hazard','Open water or wetland','Slope suitability','Distance to population center','Distance to major road','Distance to operating nuclear facility','Nuclear research facilities','Distance to substation']
BENEFIT=[False,True,True,True,False,True,True,True,False,False,False,False,True,False,False,True,True,False,False,True,False]
UNITS=['Count','0 or 1','Currency / kWh','0 or 1','Currency / year','Energy / year','Mass / year','0 or 1','Count','Count','0 or 1','0 or 1','0 or 1','0 or 1','0 or 1','0 or 1','Distance','Distance','Distance','Count','Distance']
BINARY={1,3,7,10,11,12,13,14,15}
COUNTS={0,8,9,19}
EPSILON=1e-6

def load_engine():
    global np,linprog,TFN
    import numpy as np
    from scipy.optimize import linprog
    TFN=np.array([[1,1,1],[2,3,4],[4,5,6],[6,7,8],[9,9,9]],dtype=float)

def fuzzy_fucom(ratings):
    """Paper Eq.10 / MATLAB cross-endpoint LP, stable order for ties.
    Tied ratings retain original criterion order, as in the supplied MATLAB.
    The LP need not have a unique optimum. Return weights, chi and residual.
    """
    ratings=np.asarray(ratings,dtype=float); n=len(ratings); order=np.argsort(-ratings,kind='stable')
    t=TFN[(max(ratings)-ratings).astype(int)]
    phi=[t[j,[0,1,2]]/t[i,[2,1,0]] for i,j in zip(order[:-1],order[1:])]
    pairs=[(order[k],order[k+1],phi[k]) for k in range(n-1)]
    pairs += [(order[k],order[k+2],phi[k]*phi[k+1]) for k in range(n-2)]
    A=[]
    for i,j,p in pairs:
        for k in range(3):
            z=np.zeros(3*n+1); z[3*i+k]=1; z[3*j+2-k]-=p[k]
            for sign in [1,-1]:
                a=sign*z.copy(); a[-1]=-1; A.append(a)
    for i in range(n):
        for k in [0,1]:
            a=np.zeros(3*n+1); a[3*i+k]=1; a[3*i+k+1]=-1; A.append(a)
    A=np.array(A); eq=np.r_[np.tile([1/6,4/6,1/6],n),0]
    objective=np.zeros(3*n+1); objective[-1]=1
    sol=linprog(objective,A_ub=A,b_ub=np.zeros(len(A)),A_eq=[eq],b_eq=[1],bounds=[(0,None)]*(3*n+1),method='highs')
    if not sol.success: raise ValueError('FUCOM optimization failed: '+sol.message)
    fuzzy=sol.x[:-1].reshape(n,3); crisp=fuzzy@np.array([1,4,1])/6
    residual=max(0,float(np.max(A@sol.x)),abs(float(eq@sol.x)-1))
    if residual>1e-7: raise ValueError('FUCOM feasibility residual exceeds tolerance.')
    return fuzzy,crisp,float(sol.x[-1]),residual



def whole_count(value,label,maximum):
    if isinstance(value,bool) or not isinstance(value,(int,float)) or not math.isfinite(value) or value!=int(value) or not 1<=value<=maximum:
        raise ValueError(f'Enter {label} as a whole number from 1 to {maximum:,}.')
    return int(value)


def calculate(ratings,site_values,included):
    """Full hierarchy, equal expert influence; exclude only at site-scoring stage.
    No cached case-study weights or legacy divisor are used.
    """
    load_engine()
    ratings=list(ratings); site_values=list(site_values); included=list(included)
    if not ratings or any(not hasattr(row,'__len__') or len(row)!=21 for row in ratings):
        raise ValueError('Each expert needs exactly 21 ratings.')
    if not site_values or any(not hasattr(row,'__len__') or len(row)!=21 for row in site_values):
        raise ValueError('Each site needs exactly 21 characteristic columns; excluded values may be blank.')
    if len(included)!=21 or any(not isinstance(v,(bool,np.bool_)) for v in included):
        raise ValueError('Provide 21 boolean inclusion choices.')
    for e,row in enumerate(ratings,1):
        for j,v in enumerate(row):
            if isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v) or not 1<=v<=5 or v!=int(v):
                raise ValueError(f'Expert {e}: enter an integer rating from 1 to 5 for {LABELS[j]}.')
    r=np.asarray(ratings,dtype=float)
    if r.ndim!=2 or r.shape[1]!=21 or len(r)==0:
        raise ValueError('Each expert needs 21 ratings.')
    bad=np.argwhere(~np.isfinite(r)|(r<1)|(r>5)|(r!=np.floor(r)))
    if len(bad):
        e,j=bad[0]; raise ValueError(f'Expert {e+1}: enter an integer rating from 1 to 5 for {LABELS[j]}.')
    use=np.asarray(included,dtype=bool)
    if use.shape!=(21,) or not use.any():raise ValueError('Select Yes for at least one subattribute on Site values.')
    expert_weights=[]
    for ratings_row in r:
        means=np.array([ratings_row[a:b].mean() for a,b in GROUPS.values()])
        # Main FUCOM solution has zero inconsistency for mean-derived comparisons.
        # V2 Appendix A uses exact mean ratios; their zero-chi solution is proportional to means.
        main=means/means.sum()
        local=np.zeros(21)
        for gi,(a,b) in enumerate(GROUPS.values()):
            _,crisp,_,_=fuzzy_fucom(ratings_row[a:b])
            local[a:b]=main[gi]*crisp
        expert_weights.append(local)
    expert_weight=np.mean(expert_weights,axis=0)
    expert_weight/=expert_weight.sum()
    site_weight=expert_weight*use; site_weight/=site_weight.sum()
    # Excluded fields are genuinely omitted; blank values there are acceptable.
    selected=np.flatnonzero(use); matrix=[]
    for i,row in enumerate(site_values):
        values=[]
        for j in selected:
            v=row[j]
            if isinstance(v,bool):v=int(v)
            if not isinstance(v,(int,float)) or not math.isfinite(v):
                raise ValueError(f'Site {i+1}: enter a numeric value for {LABELS[j]}, or exclude it for all sites.')
            if j!=5 and v<0:raise ValueError(f'Site {i+1}: {LABELS[j]} cannot be negative.')
            if j in BINARY and v not in (0,1):raise ValueError(f'Site {i+1}: {LABELS[j]} must be 0 or 1.')
            if j in COUNTS and v!=int(v):raise ValueError(f'Site {i+1}: {LABELS[j]} must be a whole count.')
            values.append(float(v))
        matrix.append(values)
    if not matrix:raise ValueError('Enter at least one site.')
    x=np.array(matrix)
    # V2 Eq.1: shift original signed imports, not a zero-replaced import column.
    for k,j in enumerate(selected):
        if j==5:x[:,k]=x[:,k]-x[:,k].min()+EPSILON
        else:x[x[:,k]==0,k]=EPSILON
    benefit=np.array(BENEFIT)[selected]; weights=site_weight[selected]
    ideal=np.where(benefit,x.max(0),x.min(0)); anti=np.where(benefit,x.min(0),x.max(0))
    normalized=np.where(benefit,x/ideal,ideal/x)
    anti_norm=np.where(benefit,anti/ideal,ideal/anti)
    S=normalized@weights; sai=weights.sum(); saai=anti_norm@weights
    km=S/saai;kp=S/sai;fm=kp/(kp+km);fp=km/(kp+km)
    utility=(km+kp)/(1+(1-fp)/fp+(1-fm)/fm)
    if not np.isfinite(utility).all():raise ValueError('Site scores could not be calculated. Check the entered values.')
    # Numerically indistinguishable scores share a rank; preserve row order.
    def ranked(values):
        rounded=np.round(values,12); order=np.argsort(-rounded,kind='stable'); out=np.empty(len(values),dtype=int)
        last=None;rank=0
        for pos,i in enumerate(order,1):
            if last is None or rounded[i]!=last:rank=pos
            out[i]=rank;last=rounded[i]
        return order,out
    attribute_order,attribute_rank=ranked(expert_weight)
    site_order,site_rank=ranked(utility)
    return {'expert_weights':expert_weight,'site_weights':site_weight,'attribute_order':attribute_order,'attribute_rank':attribute_rank,'scores':utility,'site_order':site_order,'site_rank':site_rank,'included':use}


def build(path):
    """Create a blank, public-facing four-sheet workbook with a native button."""
    import xlsxwriter
    from pyopenvba import ExcelFile
    if path.exists():raise FileExistsError('Choose a new filename; the generator does not overwrite user workbooks.')
    path.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='fusion_vba_') as temp:
        template=Path(temp)/'template.xlsm'
        with ExcelFile.create_new(template) as vba:
            vba.set_module('Module1',(ROOT/'Refresh.bas').read_text(encoding='ascii'))
            vba.set_module('ThisWorkbook',(ROOT/'ThisWorkbook.cls').read_text(encoding='ascii'))
            vba.save()
        with zipfile.ZipFile(template) as z:(Path(temp)/'vbaProject.bin').write_bytes(z.read('xl/vbaProject.bin'))
        w=xlsxwriter.Workbook(path); w.add_vba_project(Path(temp)/'vbaProject.bin');w.set_vba_name('ThisWorkbook')
        w.set_properties({'title':'Fusion site selection tool','subject':'Expert-informed site ranking','comments':'Blank general-purpose template; methodology referenced in README.'})
        sheets={n:w.add_worksheet(n) for n in ['Inputs','Site values','Attribute ranking','Site ranking']}
        normal=w.add_format({'font_name':'Arial','font_size':10,'valign':'vcenter'})
        title=w.add_format({'font_name':'Arial','font_size':15,'bold':True,'font_color':'#203864'})
        header=w.add_format({'font_name':'Arial','font_size':10,'bold':True,'font_color':'white','bg_color':'#203864','text_wrap':True,'valign':'vcenter','align':'center'})
        entry=w.add_format({'font_name':'Arial','font_size':10,'bg_color':'#FFF2CC','valign':'vcenter'})
        note=w.add_format({'font_name':'Arial','font_size':10,'font_color':'#595959'})
        link=w.add_format({'font_name':'Arial','font_size':11,'font_color':'#0563C1','underline':True,'bold':True})
        for idx,(name,s) in enumerate(sheets.items(),1):
            s.set_vba_name('Sheet'+str(idx));s.hide_gridlines(2);s.set_default_row(20);s.set_column('A:Z',20,normal);s.set_zoom(90)
            s.write('A2',{'Inputs':'Fusion site selection','Site values':'Site values','Attribute ranking':'Subattribute weights and ranking','Site ranking':'All-site ranking'}[name],title)
        s=sheets['Inputs'];s.set_tab_color('#203864');s.set_column('A:A',25,normal);s.set_column('B:B',28,normal);s.set_column('C:W',21,normal)
        s.write('A4','Number of experts');s.write_blank('B4',None,entry);s.write('A5','Number of sites');s.write_blank('B5',None,entry)
        s.data_validation('B4',{'validate':'integer','criteria':'between','minimum':1,'maximum':1048564,'input_title':'Number of experts','input_message':'The input table expands when this count changes.','error_title':'Whole number required','error_message':'Enter a positive whole number within the sheet limit.'})
        s.data_validation('B5',{'validate':'integer','criteria':'between','minimum':1,'maximum':1048570,'error_message':'Enter a positive whole number within the sheet limit.'})
        s.insert_button('D4',{'macro':'RefreshResults','caption':'Refresh results','width':165,'height':42,'x_offset':8})
        s.write_url('G4',"internal:'Attribute ranking'!A1",link,'View subattribute ranking')
        s.write_url('G5',"internal:'Site ranking'!A1",link,'View all site rankings')
        s.write_url('G7',"internal:'Site values'!A1",link,'Enter site values')
        s.write('A7','Status');s.write('B7','Enter the counts, ratings and site values.',note)
        s.write('A8','Last refresh (UTC)');s.write_blank('B8',None,normal)
        s.write('A9','Rating scale: 1 Not important; 2 Less important; 3 Moderately important; 4 Important; 5 Extremely important.',note)
        s.write('A10','Fill ratings for every subattribute. To omit missing site data, choose No above that column on Site values.',note)
        headers=['Expert','Name (optional)']+LABELS
        columns=[{'header':h,'header_format':header,'format':normal if i==0 else entry} for i,h in enumerate(headers)]
        s.add_table(11,0,21,22,{'name':'ExpertInputs','style':'Table Style Medium 2','columns':columns,'banded_rows':False})
        for rr in range(12,22):
            for cc in range(1,23):s.write_blank(rr,cc,None,entry)
        s.set_row(11,62);s.freeze_panes(12,2)
        s.data_validation('C13:W1048576',{'validate':'integer','criteria':'between','minimum':1,'maximum':5,'error_message':'Enter an integer rating from 1 to 5.'})
        s=sheets['Site values'];s.set_column('A:A',18,normal);s.set_column('B:C',28,normal);s.set_column('D:Z',21,normal)
        s.write('A3','Use for site ranking');s.write('A4','Units (use consistently)');s.write('A5','Preferred value')
        s.write('F1','Choose No if this information is unavailable for your sites.',note)
        for j in range(21):
            s.write(2,j+5,'Yes',entry);s.write(3,j+5,UNITS[j],entry);s.write(4,j+5,'Higher' if BENEFIT[j] else 'Lower',note)
        s.data_validation('F3:Z3',{'validate':'list','source':['Yes','No'],'error_message':'Choose Yes or No.'})
        site_headers=['Site ID','Site name (optional)','Location (optional)','Latitude (optional)','Longitude (optional)']+LABELS
        columns=[{'header':h,'header_format':header,'format':normal if i==0 else entry} for i,h in enumerate(site_headers)]
        s.add_table(5,0,105,25,{'name':'SiteInputs','style':'Table Style Medium 2','columns':columns,'banded_rows':False})
        for rr in range(6,106):
            for cc in range(1,26):s.write_blank(rr,cc,None,entry)
        s.set_row(5,62);s.freeze_panes(6,3)
        for sheet,headers in [('Attribute ranking',['Rank','Subattribute','Expert weight','Use for sites','Weight used for sites']),('Site ranking',['Rank','Site ID','Site name','Location','Suitability score'])]:
            s=sheets[sheet];s.write('A3','Complete Inputs and Site values, then click Refresh results.',note)
            s.write_url('G2',"internal:Inputs!A1",link,'Back to inputs')
            s.write_row(5,0,headers,header);s.set_row(5,35);s.freeze_panes(6,0)
            s.set_column('A:A',10,normal);s.set_column('B:B',44 if sheet=='Attribute ranking' else 15,normal);s.set_column('C:C',20 if sheet=='Attribute ranking' else 45,normal);s.set_column('D:E',25,normal)
            s.write('A4','See the accompanying paper for methodology.',note)
        w.close()
    return path


def com_inputs(book):
    """Read committed, unsaved Excel inputs. Only the selected counts contribute."""
    s=book.Worksheets('Inputs');sites=book.Worksheets('Site values')
    if list(s.Range('C12:W12').Value[0])!=LABELS or list(sites.Range('F6:Z6').Value[0])!=LABELS:
        raise ValueError('The predefined characteristic columns have changed. Restore their original names and order.')
    if list(sites.Range('F5:Z5').Value[0])!=['Higher' if b else 'Lower' for b in BENEFIT]:
        raise ValueError('The predefined preference directions have changed. Restore the original labels.')
    n=whole_count(s.Range('B4').Value,'the number of experts',1048564)
    m=whole_count(s.Range('B5').Value,'the number of sites',1048570)
    selections=[str(x).strip() if x is not None else '' for x in sites.Range('F3:Z3').Value[0]]
    if any(x not in ['Yes','No'] for x in selections):raise ValueError('Choose Yes or No above every site characteristic.')
    ratings=s.Range(f'C13:W{12+n}').Value
    raw=sites.Range(f'A7:Z{6+m}').Value
    units=sites.Range('F4:Z4').Value[0]
    for j,included in enumerate(selections):
        if included=='Yes' and (units[j] is None or str(units[j]).strip()==''):
            raise ValueError(f'Enter the unit for {LABELS[j]} on Site values.')
    return n,m,ratings,raw,[x=='Yes' for x in selections]


def clear_outputs(book,message):
    for name in ['Attribute ranking','Site ranking']:
        sheet=book.Worksheets(name)
        end=max(7,sheet.UsedRange.Row+sheet.UsedRange.Rows.Count-1)
        sheet.Range(f'A7:E{end}').ClearContents()
        sheet.Range('A3').Value=message


def refresh_book(book):
    """Shared by the Refresh button, CLI and native Excel integration tests."""
    app=book.Application; previous=app.EnableEvents;screen=app.ScreenUpdating
    app.EnableEvents=False;app.ScreenUpdating=False
    try:
        n,m,ratings,raw,included=com_inputs(book)
        result=calculate(ratings,[list(row[5:]) for row in raw],included)
        if repr((n,m,ratings,raw,included))!=repr(com_inputs(book)):
            raise ValueError('Inputs changed during calculation. Click Refresh results again.')
        clear_outputs(book,'')
        attributes=[]
        for j in result['attribute_order']:
            attributes.append((int(result['attribute_rank'][j]),LABELS[j],float(result['expert_weights'][j]),'Yes' if included[j] else 'No',float(result['site_weights'][j])))
        a=book.Worksheets('Attribute ranking');a.Range('A7:E27').Value=tuple(attributes)
        a.Range('C7:C27').NumberFormat='0.00%';a.Range('E7:E27').NumberFormat='0.00%'
        site_rows=[]
        for i in result['site_order']:
            sid=raw[i][0] if raw[i][0] not in [None,''] else int(i)+1
            name=raw[i][1] if raw[i][1] not in [None,''] else f'Site {sid}'
            location=raw[i][2] if raw[i][2] is not None else ''
            site_rows.append((int(result['site_rank'][i]),sid,str(name),str(location),float(result['scores'][i])))
        output=book.Worksheets('Site ranking');output.Range(f'A7:E{6+m}').Value=tuple(site_rows)
        output.Range(f'E7:E{6+m}').NumberFormat='0.000000'
        if output.AutoFilterMode:output.AutoFilterMode=False
        output.Range(f'A6:E{6+m}').AutoFilter()
        output.Range(f'A7:E{6+m}').Font.Name='Arial';output.Range(f'A7:E{6+m}').Font.Size=10
        now=datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S UTC')
        summary=f'{n:,} experts; {m:,} sites; {sum(included)} subattributes included.'
        a.Range('A3').Value=summary;output.Range('A3').Value=summary
        a.Range('A4').Value='Expert weights total 100%. Site weights exclude omitted characteristics and total 100%.'
        output.Range('A4').Value='Higher scores indicate greater relative suitability. Equal scores share a rank.'
        book.Worksheets('Inputs').Range('B7').Value='Updated. '+summary
        book.Worksheets('Inputs').Range('B8').Value=now
        app.Calculate()
        return result
    except Exception as exc:
        clear_outputs(book,'Inputs need attention. Return to Inputs for details.')
        book.Worksheets('Inputs').Range('B7').Value=str(exc)
        raise
    finally:
        app.EnableEvents=previous;app.ScreenUpdating=screen


def attach_book(path):
    import win32com.client
    # Bind by this workbook's moniker; do not use whichever workbook is active.
    return win32com.client.GetObject(str(path.resolve()))


def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('action',choices=['create','refresh-open','refresh-file']);p.add_argument('--workbook',type=Path,default=ROOT/'Fusion_Siting_Tool.xlsm');a=p.parse_args()
    if a.action=='create':
        print(build(a.workbook));return
    if sys.platform!='win32':raise RuntimeError('The Refresh button requires Windows desktop Excel. The numerical calculate() function is platform independent.')
    if a.action=='refresh-open':
        book=attach_book(a.workbook);refresh_book(book)
    else:
        import win32com.client
        app=win32com.client.DispatchEx('Excel.Application');app.Visible=False;app.DisplayAlerts=False;book=None
        try:
            book=app.Workbooks.Open(str(a.workbook.resolve()))
            if book.ReadOnly:raise RuntimeError('Close the workbook in Excel before using refresh-file.')
            refresh_book(book);book.Save()
        finally:
            if book is not None:book.Close(False)
            app.Quit()

if __name__=='__main__':
    try:main()
    except Exception as exc:
        (ROOT/'refresh_error.log').write_text(str(exc),encoding='utf8')
        if sys.executable.lower().endswith('pythonw.exe'):
            import ctypes
            ctypes.windll.user32.MessageBoxW(0,str(exc),'Fusion siting: input required',0x30)
        else:print(str(exc),file=sys.stderr)
        raise SystemExit(1)

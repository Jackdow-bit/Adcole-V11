# -*- coding: utf-8 -*-
"""Reporte NoK ENGICOM V10: Línea 1, Línea 2 y Acumulado, persistencia SQLite."""
import os, tempfile, gc, uuid
from pathlib import Path
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from engicom_backend import (initialize,process,metrics,capability,pareto_data,data_view,errors,export_excel,export_pdf,SCOPES,point_filter_options,point_series)

st.set_page_config(page_title='Reporte NoK | ENGICOM',page_icon='📊',layout='wide')
st.markdown('''<style>.block-container{padding-top:1.1rem;max-width:1600px}[data-testid="stMetric"]{background:#f2f6fa;border:1px solid #dce5ee;padding:14px;border-radius:12px}h1,h2,h3{letter-spacing:-.02em}</style>''',unsafe_allow_html=True)

def safe_df(df,**kwargs):
    d=df.copy()
    for c in d.columns:
        if d[c].dtype=='object':d[c]=d[c].map(lambda v: '' if v is None or (isinstance(v,float) and pd.isna(v)) else str(v))
    st.dataframe(d,**kwargs)

def pfig(d,title):
    fig=go.Figure()
    if d.empty:fig.add_annotation(text='Sin registros NOK',xref='paper',yref='paper',x=.5,y=.5,showarrow=False)
    else:
        fig.add_bar(x=d.Etiqueta.astype(str),y=d['Piezas NOK'],name='Piezas NOK',marker_color='#137C8B')
        d=d.copy();d['Acumulado %']=100*d['Piezas NOK'].cumsum()/d['Piezas NOK'].sum()
        fig.add_scatter(x=d.Etiqueta.astype(str),y=d['Acumulado %'],name='% acumulado',yaxis='y2',mode='lines+markers',line=dict(color='#E09F3E',width=3))
    fig.update_layout(title=title,height=420,yaxis_title='Piezas únicas NOK',yaxis2=dict(title='% acumulado',overlaying='y',side='right',range=[0,105]),legend=dict(orientation='h',y=1.12),margin=dict(t=70,b=80))
    return fig

def main():
    st.title('📊 Reporte NoK | ENGICOM')
    st.caption('Revisión de pruebas: ENG-V15-BASE-001 | V15 integrada (validación estructural; Excel escritorio pendiente)')
    st.caption('Calidad dimensional y chatter · Línea 1 / Línea 2 / Acumulado · Pareto · distribución · Pp/Ppk · detalle por pieza · Excel y PDF')
    with st.sidebar:
        st.header('Entrada de datos')
        files=st.file_uploader('PDF y/o ZIP',type=['pdf','zip'],accept_multiple_files=True)
        st.caption('Para 2,500 PDF, comprímelos en ZIP. Se guardan temporalmente en disco y se procesan uno por uno.')
        g1=st.text_input('Gage ID asignado a Línea 1','8377')
        g2=st.text_input('Gage ID asignado a Línea 2','8375')
        st.caption('La leyenda explícita "Line 2" tiene prioridad. Equipos desconocidos se clasifican como Sin identificar.')
        topn=st.slider('Elementos en Pareto',5,30,15)
        st.caption('Las nuevas cargas se agregan a la base actual; los PDF ya aceptados se omiten.')
        confirm=st.checkbox('Confirmar inicio de una base nueva')
        if st.button('🗑️ Limpiar resultados de esta sesión',disabled=not confirm):
            for key in ('engicom_db','engicom_exports','engicom_pending','daily_confirmed','daily_date','daily_time'):
                st.session_state.pop(key,None)
            st.rerun()
        pending=st.session_state.get('engicom_pending',[])
        resume=st.button('Reanudar / reintentar última carga',disabled=not pending)
        add=st.button('🚀 Agregar reportes',type='primary',width='stretch',disabled=not files)
    if add or resume:
        st.session_state.pop('engicom_exports',None)
        st.session_state.pop('daily_confirmed',None)
        dbpath=st.session_state.get('engicom_db')
        if not dbpath or not os.path.exists(dbpath):
            folder=Path(tempfile.mkdtemp(prefix='engicom_'))
            dbpath=str(folder/'data.sqlite')
            st.session_state['engicom_db']=dbpath
        paths=list(pending)
        if add:
            folder=Path(tempfile.mkdtemp(prefix='batch_',dir=str(Path(dbpath).parent)))
            for f in files:
                sub=folder/uuid.uuid4().hex
                sub.mkdir()
                path=sub/Path(f.name).name
                with path.open('wb') as out:
                    f.seek(0)
                    while True:
                        block=f.read(1024*1024)
                        if not block:break
                        out.write(block)
                paths.append(str(path))
        st.session_state['engicom_pending']=paths
        db=initialize(dbpath)
        progress=st.progress(0);status=st.empty()
        def update(done,total,name):
            progress.progress(min(done/max(total,1),1));status.write(f'Procesando {done:,}/{total:,}: {name}')
        try:
            stats=process(paths,db,g1,g2,progress=update)
            st.success(f"Nuevos reportes aceptados: {stats['accepted']:,} · Duplicados: {stats['duplicates']:,} · Incidencias: {stats['failures']:,}")
            if not stats['failures']:
                st.session_state['engicom_pending']=[]
                for p in paths:
                    try:Path(p).unlink()
                    except OSError:pass
            else:
                st.warning('Se conservaron los archivos de la carga para reintentar. Los reportes aceptados no se duplicarán.')
        except Exception as exc:
            st.error(f'Carga interrumpida: {exc}. Los PDF confirmados se conservan; usa Reanudar.')
        finally:
            db.close()
            gc.collect()
    path=st.session_state.get('engicom_db')
    if not path or not os.path.exists(path):
        st.info('Carga reportes PDF individuales o un ZIP para comenzar. El análisis distingue Línea 1, Línea 2 y Acumulado.')
        return
    db=initialize(path)
    try:
        counts=pd.read_sql_query('SELECT line AS Línea,COUNT(*) AS Piezas FROM pieces WHERE nrows>0 GROUP BY line',db)
        st.subheader('Identificación de línea');safe_df(counts,width='stretch',hide_index=True)
        present=set(counts['Línea']) if not counts.empty else set()
        if 'Línea 2' not in present:st.warning('No se identificaron piezas de Línea 2. Verifica que sus PDF estén incluidos en la carga y que el Gage ID corresponda al configurado.')
        if 'Sin identificar' in present:st.warning('Existen piezas sin línea identificada. Revisa el Gage ID y la leyenda del encabezado del PDF.')
        scope=st.radio('Vista de resultados',SCOPES,horizontal=True,index=0)
        summary,reg,ps=metrics(db,scope)
        caps=capability(db,scope)
        pieces=len(ps);bad=int(ps.Resultado.eq('Nok').sum());good=pieces-bad
        a,b,c,e,f=st.columns(5)
        a.metric('Piezas analizadas',f'{pieces:,}');b.metric('Piezas OK',f'{good:,}');c.metric('Piezas NOK',f'{bad:,}');e.metric('FTQ',f'{100*good/pieces:.2f}%' if pieces else '—')
        f.metric('Mediciones NOK',f"{int(summary.loc[summary.Metrica.eq('Total de mediciones NOK'),'Valor'].iloc[0]):,}")
        tabs=st.tabs(['🏁 Ejecutivo','🎯 Pareto','📦 Distribución','📍 Puntos individuales','📐 Pp / Ppk','🔎 Reportes individuales','📤 Exportar'])
        with tabs[0]:
            l,r=st.columns([1,1.2])
            with l:
                fig=go.Figure(data=[go.Pie(labels=['OK','NOK'],values=[good,bad],hole=.62,marker_colors=['#159A80','#D9485F'])]);fig.update_layout(title='Resultado por pieza',height=360,margin=dict(t=55,b=10));st.plotly_chart(fig,width='stretch')
            with r:
                st.subheader('Resumen ejecutivo');safe_df(summary,width='stretch',hide_index=True)
                st.subheader('REG 5 · (5) 301–400 UPR');safe_df(reg,width='stretch',hide_index=True)
            st.subheader('Piezas con más mediciones NOK');safe_df(ps.sort_values('Mediciones NOK',ascending=False).head(100),width='stretch',hide_index=True)
        with tabs[1]:
            for col in ['Caracteristica','Pieza']:
                st.plotly_chart(pfig(pareto_data(db,scope,col,topn),f'Pareto por {col} · Top {topn}'),width='stretch')
            areas=pd.read_sql_query('SELECT DISTINCT area FROM measurements ORDER BY area',db).area.tolist()
            area=st.selectbox('Área',areas)
            if area:st.plotly_chart(pfig(pareto_data(db,scope,'Caracteristica',topn,area),f'Pareto · {area}'),width='stretch')
        with tabs[2]:
            chars=pd.read_sql_query('SELECT DISTINCT characteristic FROM measurements ORDER BY characteristic',db).characteristic.tolist()
            ch=st.selectbox('Característica',chars)
            if ch:
                df=data_view(db,scope,char=ch,limit=10000).dropna(subset=['Medicion'])
                if not df.empty:
                    fig=px.box(df,x='Area',y='Medicion',color='Area',points='all',hover_data=['Pieza','Nombre del archivo'],title=f'Boxplot y valores individuales · {ch}')
                    for col,label,color in [('Min','LSL','#D97706'),('Max','USL','#DC2626')]:
                        z=df[col].dropna()
                        if not z.empty:fig.add_hline(y=z.iloc[0],line_dash='dash',line_color=color,annotation_text=label)
                    st.plotly_chart(fig,width='stretch')
                    st.plotly_chart(px.histogram(df,x='Medicion',color='Area',marginal='box',nbins=40,title=f'Histograma · {ch}',opacity=.75),width='stretch')
                    safe_df(df,width='stretch',hide_index=True)
                    if len(df)>=10000:st.caption('Vista limitada a 10,000 mediciones. Los indicadores y exportaciones usan el conjunto completo.')
        with tabs[3]:
            st.subheader('Tabla de mediciones individuales por leva o apoyo')
            st.caption('Datos consultados desde SQLite por característica y elemento. Los límites son los del dibujo de ingeniería.')
            families=point_filter_options(db,scope)
            if not families:
                st.info('No existen mediciones para esta selección.')
            else:
                family=st.selectbox('Familia de medición',families,key='pt_family')
                characteristics=point_filter_options(db,scope,family=family)
                if characteristics:
                    characteristic=st.selectbox('Característica',characteristics,key='pt_characteristic')
                    elements=point_filter_options(db,scope,family=family,characteristic=characteristic)
                    is_leva=family in ('Levas','chatter Levas')
                    element_label='Leva' if is_leva else 'Apoyo'
                    options=['Todos']+elements
                    selected=st.selectbox(element_label,options,key='pt_element')
                    max_points=st.select_slider('Puntos visibles por página',options=[100,250,500,1000,2500],value=500)
                    page=st.number_input('Página de tabla',min_value=1,value=1,step=1,key='pt_page')
                    points,total=point_series(db,scope,family,characteristic,None if selected=='Todos' else selected,max_points,(page-1)*max_points)
                    st.caption(f'Mediciones coincidentes: {total:,} · Mostrando {len(points):,} · Página {page:,}')
                    if points.empty:
                        st.info('No hay mediciones en esta página.')
                    else:
                        points=points.copy()
                        points['Orden']=(page-1)*max_points+np.arange(1,len(points)+1)
                        points['Estado']=points['Resultado'].astype(str).str.lower().map(lambda x:'NOK' if x=='nok' else 'OK')
                        points['Elemento']=points['Leva' if is_leva else 'Apoyo'].fillna('Sin elemento').astype(str)
                        points['Caracteristica']=characteristic
                        table=points[['Orden','Pieza','Archivo','Linea','Area','Elemento','Caracteristica','Valor','LSL','USL','Estado']].copy()
                        st.dataframe(table,width='stretch',hide_index=True,height=440)
                        st.download_button('⬇️ Descargar tabla visible (CSV)',table.to_csv(index=False).encode('utf-8-sig'),file_name='ENGICOM_tabla_mediciones.csv',mime='text/csv')
                        if st.checkbox('Mostrar gráfica de puntos individuales',value=False,key='pt_show_graph'):
                            fig=px.scatter(points,x='Orden',y='Valor',color='Estado',symbol='Estado',
                            color_discrete_map={'OK':'#159A80','NOK':'#D9485F'},
                            hover_data=['Pieza','Archivo','Linea','Elemento','Area','LSL','USL'],
                            title=f'{characteristic} · {element_label}: {selected} · {scope}')
                            fig.update_traces(marker=dict(size=8))
                            for bound,color in [('LSL','#D97706'),('USL','#DC2626')]:
                                for val in sorted(points[bound].dropna().unique()):
                                    fig.add_hline(y=float(val),line_dash='dash',line_color=color,
                                        annotation_text=f'{bound}: {val:g}',annotation_position='top left')
                            fig.update_layout(height=490,xaxis_title='Secuencia de medición (orden de pieza)',
                                yaxis_title='Valor medido',legend_title='Resultado',hovermode='closest')
                            st.plotly_chart(fig,width='stretch')
                        if selected=='Todos':
                            st.caption('Para analizar tendencias comparables, selecciona una leva o apoyo específico.')
        with tabs[4]:
            st.caption('Pp/Ppk calculados con desviación estándar global muestral. No demuestran estabilidad; valida los límites de ingeniería.')
            areas=['Todas']+sorted(caps.Area.dropna().unique().tolist()) if not caps.empty else ['Todas']
            af=st.selectbox('Filtrar área para capacidad',areas)
            cv=caps if af=='Todas' else caps[caps.Area.eq(af)]
            safe_df(cv.round(6),width='stretch',hide_index=True)
            valid=cv.dropna(subset=['Ppk']).copy()
            if not valid.empty:
                valid['Grupo']=valid.Area.astype(str)+' · '+valid.Caracteristica.astype(str)
                fig=px.bar(valid.sort_values('Ppk'),x='Ppk',y='Grupo',orientation='h',color='Ppk',color_continuous_scale='RdYlGn',title='Ppk por característica');fig.add_vline(x=1.33,line_dash='dash',line_color='#15324B');fig.update_layout(height=max(420,len(valid)*25));st.plotly_chart(fig,width='stretch')
        with tabs[5]:
            search=st.text_input('Buscar pieza o nombre de PDF');result=st.selectbox('Resultado',['Todos','Ok','Nok'])
            page=st.number_input('Página de resultados (1,000 mediciones por página)',min_value=1,value=1,step=1)
            v=data_view(db,scope,search=search,result=None if result=='Todos' else result,limit=1000,offset=(page-1)*1000)
            safe_df(v,width='stretch',hide_index=True,height=480)
            st.subheader('Registros NOK');safe_df(data_view(db,scope,result='Nok',limit=1000),width='stretch',hide_index=True,height=300)
        with tabs[6]:
            st.caption('Las exportaciones se generan bajo demanda. Incluyen la línea seleccionada y la columna Línea en Excel.')
            x,y=st.columns(2)
            dashboards=x.checkbox('Incluir dashboards dinámicos de Excel',value=True,help='Desmarca para omitir solamente los cuatro dashboards con segmentadores.')
            daily_report=scope=='Acumulado'
            daily_cutoff=None
            if daily_report:
                from datetime import datetime
                from zoneinfo import ZoneInfo
                st.info('Daily Quality Report se incluye automáticamente en este Excel. Para reportar 24 horas, carga únicamente los PDF del periodo en una base nueva. No se crea ninguna imagen adicional.')
                confirmed=st.checkbox('Confirmo que toda la base cargada corresponde a las 24 horas del corte',key='daily_confirmed')
                if confirmed:
                    now=datetime.now(ZoneInfo('America/Monterrey'))
                    a,b=st.columns(2)
                    date=a.date_input('Fecha de corte',value=now.date(),key='daily_date')
                    time=b.time_input('Hora de corte (Saltillo)',value=now.time().replace(second=0,microsecond=0),key='daily_time')
                    daily_cutoff=datetime.combine(date,time)
            else:
                st.caption('Selecciona Acumulado para incluir Daily Quality Report de ambos Adcole en el Excel.')
            if x.button('Preparar Excel completo'):
                with st.spinner('Generando Excel en modo escritura secuencial...'):
                    st.session_state.pop('engicom_exports',None)
                    warnings=[]
                    data=export_excel(db,scope,dashboards=dashboards,on_warning=warnings.append,daily_report=daily_report,daily_cutoff=daily_cutoff)
                    st.session_state['engicom_exports']={
                        'scope':scope, 'dashboards':dashboards, 'daily_cutoff':daily_cutoff,
                        'xlsx':data, 'warnings':warnings,
                    }
            if y.button('Preparar dashboard PDF'):
                with st.spinner('Generando PDF ejecutivo...'):
                    st.session_state['engicom_exports']={'scope':scope,'pdf':export_pdf(db,scope,topn)}
            exp=st.session_state.get('engicom_exports',{})
            if exp.get('scope')==scope and exp.get('dashboards',dashboards)==dashboards and exp.get('daily_cutoff')==daily_cutoff:
                for message in exp.get('warnings',[]):st.warning(message)
                if exp.get('xlsx'):st.download_button('⬇️ Descargar Excel completo',exp['xlsx'],file_name=f'Engicom_{scope.replace(" ","_")}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                if exp.get('pdf'):st.download_button('⬇️ Descargar dashboard PDF',exp['pdf'],file_name=f'Engicom_{scope.replace(" ","_")}.pdf',mime='application/pdf')
            err=errors(db)
            if not err.empty:st.warning(f'{len(err)} reportes con incidencias');safe_df(err,width='stretch',hide_index=True)
    finally:db.close()

if __name__=='__main__':main()

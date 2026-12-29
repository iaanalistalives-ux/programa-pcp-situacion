# -*- coding: utf-8 -*-
"""Lee "PEDIDOS SITUACION ACTUAL dd-mm.xlsm" de PCP (\\\\serverfs\\mejoras\\PCP\\SITUACION ACTUAL) y lo compara con la base.
  python -I cargar_situacion.py "<ruta>"            -> solo revisa y compara
  python -I cargar_situacion.py "<ruta>" --enviar   -> deja lo leido en la tabla de espera sync_carga_archivo; Claude lo aplica
                                                      desde su conexion con: select sop_cargar_situacion(<id>)
Hojas: DATA (columnas A a BH), Hoja2 (XFTY que escribe PCP) y detalle (solo la P.O. de las OP nuevas).
El Excel nunca va a GitHub ni se modifica. Las fechas de despacho escritas en la herramienta no se tocan."""
import sys, io, re, json, datetime, urllib.request
import openpyxl
SB = 'https://xxfufpddgoyhbotjmaiy.supabase.co'
KEY = 'sb_publishable_1g-n6UT70EUlNAo8Lyc04w_jKR4LpXZ'
# columna (desde 0) -> (titulo esperado sin espacios ni puntos, campo)
COLS = '''CLIENTE cliente|O/P op_descripcion|COMB comb|REQUERIDAS requeridas|REQPROD req_prod|GIRADO girado|CORTADO cortado|STOCKENCORTE stock_en_corte|ESTANTERIACORTE estanteria_corte|%ESTANTCORTE pct_estant_corte|ENSERVPRECOST en_serv_pre_cost|CORTEMERMAS corte_mermas|SALDOSXCOSER saldos_x_coser|HABILITADAS habilitadas|%HABILIT pct_habilit|CONFECLIVES confec_lives|CONFECSERVICIO confec_servicio|CONFECMERMA confec_merma|CONFECCIONADAS confeccionadas|%CONFECC pct_confecc|TRANSITO transito|POST-COSTSERVICIO post_cost_servicio|POST-COSTMERMAS post_cost_mermas|POST-COSTMUESTRAS post_cost_muestras|POST-COSTSEGUNDAS post_cost_segundas|%POSTCOSTSEG pct_post_cost_seg|ENINSP en_insp|INGRESOSAACABADOS ingresos_acabados|%INGRESOSAACAB pct_ingresos_acab|ACABADOSLIVES acabados_lives|%ACABLIVES pct_acab_lives|ACABADOSSERVICIO acabados_servicio|ACABADOSPRIMERA acabados_primera|ENCAJADAS encajadas|%ENCAJADAS pct_encajadas|XDESPACHAR x_despachar|DESPACHADAS despachadas|SALDOSPCOST saldos_p_cost|PORCORTAR por_cortar|PORINGLINEA por_ing_linea|PORCOSER por_coser|PORACABAR por_acabar|ENSEGUNDAFASE en_segunda_fase|ENTRANSITOPORENVCOST en_transito_env_cost|ESTANTERIAPORENVCOST estanteria_env_cost|ENCOSTURA en_costura|FECDESPACHOEXFACT fec_despacho_exfact|FECRECEPCIÓNDDP fec_recepcion_ddp|FECENTREGAINICIO fec_entrega_inicio|FECENTREGAFIN fec_entrega_fin|FECPRIMERGIRADO fec_primer_girado|FECULTIMOGIRADO fec_ultimo_girado|PAÑOSENVIADOS panos_enviados|PAÑOSRECIBIDOS panos_recibidos|KGSENVIADOS kgs_enviados|KGSPROCESO kgs_proceso|FEC1ERENVIO fec_1er_envio|FECULTENVIO fec_ult_envio|FEC1RARECEPCION fec_1ra_recepcion|FECULTRECEPCION fec_ult_recepcion'''
COLS = [c.rsplit(' ', 1) for c in COLS.split('|')]
lim = lambda s: re.sub(r'[\s.]+', '', str(s or '')).upper()


def fecha(v, donde):
    if v is None or v == '': return None
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, (int, float)): return (datetime.date(1899, 12, 30) + datetime.timedelta(int(v))).isoformat()
    raise SystemExit('Fecha que no se entiende en %s: %r. No se carga nada.' % (donde, v))


def leer(ruta):
    with open(ruta, 'rb') as f: b = openpyxl.load_workbook(io.BytesIO(f.read()), data_only=True, read_only=True)
    D = [list(r) for r in b['DATA'].iter_rows(max_col=62, values_only=True)]
    cab = D[5]
    for i, (t, _) in enumerate(COLS):
        if lim(cab[i]) != t: raise SystemExit('La hoja DATA cambio de forma: columna %d dice %r y se esperaba %s. No se carga nada.' % (i + 1, cab[i], t))
    filas, vistas = [], set()
    for r in D[6:]:
        if not r[1]: continue
        op = re.match(r'\s*(\d+)', str(r[1])); est = re.findall(r'\((\d+[A-Z0-9-]*)\)', str(r[1]))
        if not op or not est: raise SystemExit('OP o estilo que no se entiende: %r. No se carga nada.' % r[1])
        x = {'op': op.group(1), 'estilo': est[-1]}
        for (t, c), v in zip(COLS, r):
            if c.startswith('fec_'): x[c] = fecha(v, c)
            elif c in ('cliente', 'op_descripcion', 'comb'): x[c] = str(v or '').strip()
            else:
                if v is not None and not isinstance(v, (int, float)): raise SystemExit('Numero que no se entiende en %s, OP %s: %r' % (c, x['op'], v))
                x[c] = v
        k = (x['op'], x['comb'])
        if k in vistas: raise SystemExit('OP y color repetidos: %s %s. No se carga nada.' % k)
        vistas.add(k); filas.append(x)
    ops = {x['op'] for x in filas}
    xf = {}
    for r in b['Hoja2'].iter_rows(min_row=3, max_col=2, values_only=True):
        if r[0] is not None and str(r[0]).strip() in ops and r[1] is not None: xf.setdefault(str(r[0]).strip(), fecha(r[1], 'XFTY'))
    po = {str(r[1]).strip(): str(r[2]).strip() for r in b['detalle'].iter_rows(min_row=4, max_col=3, values_only=True) if r[1] and r[2] and str(r[1]).strip() in ops}
    return filas, xf, po


def pedir(ruta, cuerpo=None):
    h = {'apikey': KEY, 'Content-Type': 'application/json', 'Prefer': 'return=representation'}
    q = urllib.request.Request(SB + '/rest/v1/' + ruta, data=None if cuerpo is None else json.dumps(cuerpo).encode('utf-8'), headers=h)
    with urllib.request.urlopen(q, timeout=90) as r: return json.loads(r.read().decode('utf-8'))


def main():
    ruta = sys.argv[1]; filas, xf, po = leer(ruta); ops = {x['op'] for x in filas}
    antes = pedir('sop_situacion?select=op,comb&limit=5000'); fe = {x['op']: x['xfty'] for x in pedir('sop_fechas?select=op,xfty&limit=5000')}
    ped = {x['op'] for x in pedir('sop_pedido?select=op&limit=5000')}; va = {x['op'] for x in antes}
    print('Archivo: %d filas, %d OP | base: %d filas, %d OP' % (len(filas), len(ops), len(antes), len(va)))
    print('OP que entran: %d | que salen: %d' % (len(ops - va), len(va - ops)))
    print('XFTY: %d cambian, %d nuevas, %d iguales, %d OP sin XFTY' % (sum(1 for o in xf if fe.get(o) and fe[o] != xf[o]), sum(1 for o in xf if not fe.get(o)), sum(1 for o in xf if fe.get(o) == xf[o]), len(ops - set(xf))))
    n = ops - ped; print('OP sin datos de pedido: %d (P.O. en el Excel: %d); ruta y minutos quedan en blanco' % (len(n), len(n & set(po))))
    print('Sumas:', {c: round(sum(x[c] or 0 for x in filas), 2) for c in ('requeridas', 'req_prod', 'girado', 'cortado', 'habilitadas', 'confeccionadas', 'encajadas', 'despachadas')})
    if '--enviar' in sys.argv:
        r = pedir('sync_carga_archivo?select=id', {'tabla': 'situacion_pcp', 'archivo': ruta.replace('\\', '/').split('/')[-1], 'usuario': 'ctalepcio', 'filas': [{'filas': filas, 'xfty': xf, 'po': {o: po[o] for o in n if o in po}}]})
        print('En espera, id', r[0]['id'])


if __name__ == '__main__': main()

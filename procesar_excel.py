import pandas as pd
from calculadora_precios import *
import json

def cargar_coeficientes(ruta_json):
    with open(ruta_json, 'r', encoding='utf-8') as f:
        data = json.load(f)
    return data

def main():
    # Carga datos
    df_precios = pd.read_excel('data/lista_precios.xlsx')
    coef_data = cargar_coeficientes('data/cof.json')

    formas_de_pago = coef_data['formas_de_pago']
    parametros_globales = coef_data['parametros_globales']

    # Preparamos listas para búsqueda
    LP_Codigos = df_precios['LP_Codigo']
    LP_Articulo = df_precios['LP_Descripcion']
    LP_Costos = df_precios['LP_Costo']
    LP_PVP_Proveedor = df_precios['LP_PVP_Proveedor']

    # Configuración default (ajusta según necesites)
    forma_pago_default = 1  # ejemplo
    Prod_CostoManual = 0  # Si tienes costo manual, de lo contrario 0

    resultados = []

    # Ejemplo: calcular para cada fila, con cuotas=1
    for idx, fila in df_precios.iterrows():
        sku = fila['LP_Codigo']
        desc = fila['LP_Descripcion']
        costo_manual = Prod_CostoManual

        # Buscar costos y pvp proveedor
        costo_sku = buscar_codigo(sku, LP_Codigos, LP_Articulo, LP_Costos)
        pvp_proveedor = buscar_codigo(sku, LP_Codigos, LP_Articulo, LP_PVP_Proveedor)

        # Para ejemplo vamos a usar cuotas = 1, puede variar
        cuotas = 1
        forma_pago = next((f for f in formas_de_pago if f['cuotas'] == cuotas), None)

        if forma_pago is None:
            print(f"Forma de pago para cuotas={cuotas} no encontrada, salto producto {sku}")
            continue

        coef_pct = forma_pago['coef_kira_dosificador'] or 1
        comision_pct = forma_pago['comision']

        pvp_base_val = pvp_base(pvp_proveedor, costo_sku, costo_manual)
        pvp_redondeado_val = round_to(pvp_base_val)
        pvp_con_coef_val = calcular_precio_con_coef(pvp_redondeado_val, coef_pct)
        comision_val = calcular_comision(pvp_redondeado_val, comision_pct)
        entrega_gravada_val = costo_manual
        entrega_no_gravada_val = entrega_no_gravada(cuotas, costo_manual, forma_pago_default)
        iva_val = calcular_iva(pvp_redondeado_val, costo_sku, comision_val, entrega_gravada_val, parametros_globales['COEF_PARA_DEDUCIR_IVA'])
        iibb_val = calcular_iibb(pvp_redondeado_val, parametros_globales['INGRESOS_BRUTOS'], parametros_globales['COEF_PARA_DESCONTAR_IVA'])
        total_final_val = calcular_total_final(pvp_redondeado_val, comision_val, entrega_gravada_val, entrega_no_gravada_val)

        resultados.append({
            'SKU': sku,
            'Descripción': desc,
            'Costo SKU': costo_sku,
            'PVP Proveedor': pvp_proveedor,
            'PVP Base': pvp_base_val,
            'PVP Redondeado': pvp_redondeado_val,
            'Coeficiente Pago': coef_pct,
            'PVP con Coef': pvp_con_coef_val,
            'Comisión': comision_val,
            'Entrega Gravada': entrega_gravada_val,
            'Entrega No Gravada': entrega_no_gravada_val,
            'IVA': iva_val,
            'IIBB': iibb_val,
            'Total Final': total_final_val,
            'Cuotas': cuotas
        })

    df_resultados = pd.DataFrame(resultados)
    df_resultados.to_excel('resultados_precio.xlsx', index=False)
    print("Archivo resultados_precio.xlsx generado.")

if __name__ == "__main__":
    main()

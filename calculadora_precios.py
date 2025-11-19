import json
import pandas as pd

def buscar_codigo(valor_buscar, lista_buscar, lista_buscar_alt, lista_resultado):
    valor_buscar = str(valor_buscar).strip().lower()
    for idx, val in enumerate(lista_buscar):
        if valor_buscar in str(val).lower():
            return lista_resultado[idx]
    if lista_buscar_alt is not None:
        for idx, val in enumerate(lista_buscar_alt):
            if valor_buscar in str(val).lower():
                return lista_resultado[idx]
    return None

def redondear_multiplos(valor, base=10):
    return round(valor / base) * base

def cargar_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def main():
    ruta_lista_precios = input("Ingresa ruta del archivo lista_precios.json: ").strip()
    ruta_coef = input("Ingresa ruta del archivo coef.json: ").strip()
    ruta_formulas = input("Ingresa ruta del archivo formulas.json: ").strip()
    forma_pago_nombre = input("Ingresa nombre de la forma de pago: ").strip()

    # Carga archivos
    coef = cargar_json(ruta_coef)
    formulas = cargar_json(ruta_formulas)
    lp = pd.read_json(ruta_lista_precios)

    # Extraer coeficientes y parámetros
    parametros = coef["parametros_globales"]
    formas_de_pago = coef["formas_de_pago"]

    ingresos_brutos_pct = parametros["INGRESOS_BRUTOS"]
    coef_descontar_iva = parametros["COEF_PARA_DESCONTAR_IVA"]
    coef_iva = 0.21  # asumido IVA 21%

    forma_pago = next((f for f in formas_de_pago if f["nombre"] == forma_pago_nombre), None)
    if forma_pago is None:
        raise ValueError(f"No se encontró la forma de pago '{forma_pago_nombre}'")

    Prod_CantidadPagos = forma_pago["cuotas"]
    coef_cuotas = [f["cuotas"] for f in formas_de_pago]
    coef_comision = [f["comision"] for f in formas_de_pago]
    coef_pct = [f["coef_kira_dosificador"] if f["coef_kira_dosificador"] is not None else 0 for f in formas_de_pago]

    LP_Codigos = lp["LP_Codigo"].tolist()
    LP_Costos = lp["LP_Costo"].tolist()
    LP_PVP_Proveedor = lp["LP_PVP_Proveedor"].tolist()
    LP_Articulo = lp["Descripción"].tolist()

    Prod_PVPBase = 1.3
    forma_pago_default = 1

    resultados = []

    for i in range(len(lp)):
        contexto = {
            "Prod_CodigoABuscar": LP_Codigos[i],
            "LP_Codigos": LP_Codigos,
            "LP_Costos": LP_Costos,
            "LP_PVP_Proveedor": LP_PVP_Proveedor,
            "LP_Articulo": LP_Articulo,
            "Prod_CostoManual": LP_Costos[i],
            "Prod_PVPProveedor": LP_PVP_Proveedor[i],
            "Prod_CostoSKU": LP_Costos[i],
            "Prod_PVPBase": Prod_PVPBase,
            "Prod_CantidadPagos": Prod_CantidadPagos,
            "coef_cuotas": coef_cuotas,
            "coef_comision": coef_comision,
            "coef_pct": coef_pct,
            "ingresos_brutos_pct": ingresos_brutos_pct,
            "coef_descontar_iva": coef_descontar_iva,
            "coef_iva": coef_iva,
            "forma_pago_default": forma_pago_default,
            "redondear_multiplos": redondear_multiplos,
            "buscar_codigo": buscar_codigo,
        }

        fila_resultado = {}
        for key, val in formulas.items():
            formula_py = val.get("formula_py")
            try:
                resultado = eval(formula_py, {}, contexto)
            except Exception as e:
                resultado = None
                print(f"Error fórmula '{key}' para SKU '{contexto['Prod_CodigoABuscar']}': {e}")
            fila_resultado[key] = resultado
            contexto[key] = resultado

        # Agrego datos identificativos para cada fila
        fila_resultado["SKU"] = contexto["Prod_CodigoABuscar"]
        fila_resultado["Descripción"] = LP_Articulo[i]
        fila_resultado["Forma_Pago"] = forma_pago_nombre
        fila_resultado["Cuotas"] = Prod_CantidadPagos

        resultados.append(fila_resultado)

    df_res = pd.DataFrame(resultados)
    df_res.to_excel("resultados_con_formulas.xlsx", index=False)
    print("Archivo 'resultados_con_formulas.xlsx' generado exitosamente.")

if __name__ == "__main__":
    main()

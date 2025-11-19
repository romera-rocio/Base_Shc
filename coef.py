import json
import pandas as pd

def elegir_opcion(lista_opciones, texto_prompt):
    print(f"\nOpciones para {texto_prompt}:")
    for i, opcion in enumerate(lista_opciones, start=1):
        print(f"{i}. {opcion}")
    while True:
        eleccion = input(f"Seleccioná {texto_prompt} (1-{len(lista_opciones)}): ").strip()
        if eleccion.isdigit() and 1 <= int(eleccion) <= len(lista_opciones):
            return lista_opciones[int(eleccion) - 1]
        print("Opción inválida, intentá de nuevo.")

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
    # Ingresar rutas
    ruta_lista_precios = input("Ingresa ruta del archivo lista_precios.json: ").strip()
    ruta_coef = input("Ingresa ruta del archivo coef.json: ").strip()
    ruta_formulas = input("Ingresa ruta del archivo formulas.json: ").strip()

    # Cargar archivos
    coef = cargar_json(ruta_coef)
    formulas = cargar_json(ruta_formulas)
    lp = pd.read_json(ruta_lista_precios)

    # Extraer opciones de forma de pago, embalajes y clientes
    formas_de_pago = [f['nombre'] for f in coef.get("formas_de_pago", [])]
    embalajes = list(coef.get("embalajes", {}).keys())

    # Para tipo de cliente, si no está explícito, usamos formas_de_pago (o lo podés definir manualmente)
    tipos_cliente = list(set(formas_de_pago))

    # Elegir opciones
    forma_pago_nombre = elegir_opcion(formas_de_pago, "Forma de Pago")
    embalaje_elegido = elegir_opcion(embalajes, "Embalaje")
    cliente_elegido = elegir_opcion(tipos_cliente, "Tipo de Cliente")

    print(f"\nElegiste Forma de Pago: {forma_pago_nombre}")
    print(f"Elegiste Embalaje: {embalaje_elegido}")
    print(f"Elegiste Tipo de Cliente: {cliente_elegido}")

    # Parámetros globales
    parametros = coef.get("parametros_globales", {})
    ingresos_brutos_pct = parametros.get("INGRESOS_BRUTOS", 0.0393)
    coef_descontar_iva = parametros.get("COEF_PARA_DESCONTAR_IVA", 0.83)
    coef_iva = 0.21  # asumido IVA 21%

    # Datos forma de pago elegida
    forma_pago = next((f for f in coef["formas_de_pago"] if f["nombre"] == forma_pago_nombre), None)
    if forma_pago is None:
        raise ValueError(f"No se encontró la forma de pago '{forma_pago_nombre}'")

    Prod_CantidadPagos = forma_pago["cuotas"]
    coef_cuotas = [f["cuotas"] for f in coef["formas_de_pago"]]
    coef_comision = [f["comision"] for f in coef["formas_de_pago"]]
    coef_pct = [f["coef_kira_dosificador"] if f["coef_kira_dosificador"] is not None else 0 for f in coef["formas_de_pago"]]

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

        # Datos adicionales
        fila_resultado["SKU"] = contexto["Prod_CodigoABuscar"]
        fila_resultado["Descripción"] = LP_Articulo[i]
        fila_resultado["Forma_Pago"] = forma_pago_nombre
        fila_resultado["Cuotas"] = Prod_CantidadPagos
        fila_resultado["Embalaje"] = embalaje_elegido
        fila_resultado["Tipo_Cliente"] = cliente_elegido

        resultados.append(fila_resultado)

    df_res = pd.DataFrame(resultados)
    nombre_archivo = "resultados_con_formulas.xlsx"
    df_res.to_excel(nombre_archivo, index=False)
    print(f"Archivo '{nombre_archivo}' generado exitosamente.")

if __name__ == "__main__":
    main()

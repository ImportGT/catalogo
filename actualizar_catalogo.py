import os
import re
import pandas as pd
import json

CONFIGURACIONES = [
    {
        "categoria": "Anillos",
        "excel": "ANILLOS.xlsx",
        "js": "anillos.js",
        "variable_js": "productosAnillos",
        "prefijo": "anillos",
        "carpeta": "imagenes/anillos"
    },
    {
        "categoria": "Aretes",
        "excel": "ARETES.xlsx",
        "js": "aretes.js",
        "variable_js": "productosAretes",
        "prefijo": "aretes",
        "carpeta": "imagenes/aretes"
    },
    {
        "categoria": "Collares",
        "excel": "COLLARES.xlsx",
        "js": "collares.js",
        "variable_js": "productosCollares",
        "prefijo": "collares",
        "carpeta": "imagenes/collares"
    },
    {
        "categoria": "Pulseras",
        "excel": "PULSERAS.xlsx",
        "js": "pulseras.js",
        "variable_js": "productosPulseras",
        "prefijo": "pulseras",
        "carpeta": "imagenes/pulseras"
    },
    {
        "categoria": "Charms Beads",
        "excel": "CHARMS BEADS.xlsx",
        "js": "charmsbeads.js",
        "variable_js": "productosCharmsBeads",
        "prefijo": "chb",
        "carpeta": "imagenes/charms_beads"
    },
    {
        "categoria": "Charms Beads Disney",
        "excel": "CHARMS BEADS DISNEY.xlsx",
        "js": "charmsbeadsdisney.js",
        "variable_js": "productosCharmsBeadsDisney",
        "prefijo": "chbd",
        "carpeta": "imagenes/charms_beads_disney"
    },
    {
        "categoria": "Charms Colgantes",
        "excel": "CHARMS COLGANTES.xlsx",
        "js": "charmscolgantes.js",
        "variable_js": "productosCharmsColgantes",
        "prefijo": "chc",
        "carpeta": "imagenes/charms_colgantes"
    },
    {
        "categoria": "Charms Colgantes Disney",
        "excel": "CHARMS COLGANTES DISNEY.xlsx",
        "js": "charmscolgantesdisney.js",
        "variable_js": "productosCharmsColgantesDisney",
        "prefijo": "chcd",
        "carpeta": "imagenes/charms_colgantes_disney"
    },
    {
        "categoria": "Charms Reflexions",
        "excel": "CHARMS REFLEXION.xlsx",
        "js": "charmsreflexion.js",
        "variable_js": "productosCharmsReflexion",
        "prefijo": "chr",
        "carpeta": "imagenes/charms_reflexion"
    },
    {
        "categoria": "Charms Muranos",
        "excel": "CHARMS MURANOS.xlsx",
        "js": "charmsmuranos.js",
        "variable_js": "productosCharmsMuranos",
        "prefijo": "chm",
        "carpeta": "imagenes/charms_muranos"
    },
    {
        "categoria": "Charms Cadenas de Seguridad",
        "excel": "CHARMS CADENAS DE SEGURIDAD.xlsx",
        "js": "charmscadenasseguridad.js",
        "variable_js": "productosCharmsCadenasSeguridad",
        "prefijo": "chcsd",
        "carpeta": "imagenes/charms_cadenasseguridad"
    },
    {
        "categoria": "Charms Clips y Topes",
        "excel": "CHARMS CLIPS Y TOPES.xlsx",
        "js": "charmsclipsytopes.js",
        "variable_js": "productosCharmsClipsYTopes",
        "prefijo": "chct",
        "carpeta": "imagenes/charms_clipsytopes"
    },
    {
        "categoria": "Charms Locket",
        "excel": "CHARMS LOCKET.xlsx",
        "js": "charmslocke.js",
        "variable_js": "productosCharmsLocket",
        "prefijo": "chl",
        "carpeta": "imagenes/charms_lockets"
    },
    {
        "categoria": "Charms ME",
        "excel": "CHARMS ME.xlsx",
        "js": "charmsme.js",
        "variable_js": "productosCharmsME",
        "prefijo": "chme",
        "carpeta": "imagenes/charms_me"
    },
    {
        "categoria": "Charms Accesorios ME",
        "excel": "CHARMS ACCESORIOS ME.xlsx",
        "js": "charmsaccesoriosme.js",
        "variable_js": "productosCharmsAccesoriosME",
        "prefijo": "chaME",
        "carpeta": "imagenes/charms_accesoriosme"
    },
    {
        "categoria": "Anillos Swarovski",
        "excel": "ANILLOS SWA.xlsx",
        "js": "anillosswa.js",
        "variable_js": "productosAnillosSwa",
        "prefijo": "anillos_swa",
        "carpeta": "imagenes/SWA/anillos_swa",
        "header_excel": 2
    },
    {
        "categoria": "Aretes Swarovski",
        "excel": "ARETES SWA.xlsx",
        "js": "aretesswa.js",
        "variable_js": "productosAretesSwa",
        "prefijo": "aretes_swa",
        "carpeta": "imagenes/SWA/aretes_swa",
        "header_excel": 3
    },
    {
        "categoria": "Pulseras Swarovski",
        "excel": "PULSERAS SWA.xlsx",
        "js": "pulserasswa.js",
        "variable_js": "productosPulserasSwa",
        "prefijo": "pulseras_swa",
        "carpeta": "imagenes/SWA/pulseras_swa",
        "header_excel": 2
    },
    {
        "categoria": "Collares Swarovski",
        "excel": "COLLARES SWA.xlsx",
        "js": "collarswa.js",
        "variable_js": "productosCollaresSwa",
        "prefijo": "collares_swa",
        "carpeta": "imagenes/SWA/collares_swa",
        "header_excel": 2
    },
    {
        "categoria": "Anillos Baño de Plata",
        "excel": "ANILLOS BP.xlsx",
        "js": "anillosbp.js",
        "variable_js": "productosAnillosBp",
        "prefijo": "anillosbp",
        "carpeta": "imagenes/BP/anillosbp",
        "header_excel": 2
    },
    {
        "categoria": "Aretes Baño de Plata",
        "excel": "ARETES BP.xlsx",
        "js": "aretesbp.js",
        "variable_js": "productosAretesBp",
        "prefijo": "aretessbp",
        "carpeta": "imagenes/BP/aretessbp",
        "header_excel": 3
    },
    {
        "categoria": "Cadenas Baño de Plata",
        "excel": "CADENAS BP.xlsx",
        "js": "cadenasbp.js",
        "variable_js": "productosCadenasBp",
        "prefijo": "cadenasbp",
        "carpeta": "imagenes/BP/cadenasbp",
        "header_excel": 2
    },
    {
        "categoria": "Pulseras Baño de Plata",
        "excel": "PULSERAS BP.xlsx",
        "js": "pulserasbp.js",
        "variable_js": "productosPulserasBp",
        "prefijo": "pulserasbp",
        "carpeta": "imagenes/BP/pulserasbp",
        "header_excel": 2
    },
    {
        "categoria": "Anillos Tous",
        "excel": "ANILLOS TOUS.xlsx",
        "js": "anillostous.js",
        "variable_js": "productosAnillosTous",
        "prefijo": "anillos_tous",
        "carpeta": "imagenes/TOUS/anillos_tous",
        "header_excel": 2
    },
    {
        "categoria": "Aretes Tous",
        "excel": "ARETES TOUS.xlsx",
        "js": "aretestous.js",
        "variable_js": "productosAretesTous",
        "prefijo": "aretes_tous",
        "carpeta": "imagenes/TOUS/aretes_tous",
        "header_excel": 2
    },
    {
        "categoria": "Collares Tous",
        "excel": "COLLARES TOUS.xlsx",
        "js": "collarestous.js",
        "variable_js": "productosCollaresTous",
        "prefijo": "collares_tous",
        "carpeta": "imagenes/TOUS/collares_tous",
        "header_excel": 2
    },
    {
        "categoria": "Dijes Tous",
        "excel": "DIJES TOUS.xlsx",
        "js": "dijestous.js",
        "variable_js": "productosDijesTous",
        "prefijo": "dijes_tous",
        "carpeta": "imagenes/TOUS/dijes_tous",
        "header_excel": 2
    }
]

def buscar_archivo_flexible(nombre_buscado):
    if os.path.exists(nombre_buscado):
        return nombre_buscado
    for f in os.listdir("."):
        if f.lower() == nombre_buscado.lower():
            return f
    return None

def actualizar_todo():
    extensiones_validas = ('jpg', 'jpeg', 'png', 'webp', 'avif', 'jxl', 'mp4', 'mov', 'webm')
    
    for conf in CONFIGURACIONES:
        cat = conf["categoria"]
        excel_esperado = conf["excel"]
        js_path = conf["js"]
        var_name = conf["variable_js"]
        prefijo = conf["prefijo"]
        carpeta = conf["carpeta"]
        header_fila = conf.get("header_excel", 0)

        print(f"\n--- Procesando categoría: {cat} ---")

        excel_path = buscar_archivo_flexible(excel_esperado)
        if not excel_path:
            print(f"⚠️ Aviso: No se encontró el archivo {excel_esperado}. Se omite esta categoría.")
            continue

        if not os.path.exists(carpeta):
            os.makedirs(carpeta, exist_ok=True)

        try:
            df = pd.read_excel(excel_path, header=header_fila)
        except Exception as e:
            print(f"⚠️ Error al leer {excel_path}: {e}")
            continue

        productos_lista = []

        for index, row in df.iterrows():
            col_id = None
            for posible_col in ['NUMERO', 'NUM.', 'ID', 'Id', 'numero', 'Número', 'ARETES', 'ANILLOS', 'PULSERAS', 'COLLARES', 'CADENAS', 'CODIGO', 'CÓDIGO', 'CHARMS', 'REF']:
                if posible_col in df.columns:
                    col_id = posible_col
                    break
            
            if not col_id or pd.isna(row[col_id]):
                if len(df.columns) > 1:
                    col_id = df.columns[0]
                else:
                    continue
                
            raw_id = row[col_id]
            raw_id_str = str(raw_id).strip()
            
            if raw_id_str.endswith('.0'):
                raw_id_str = raw_id_str[:-2]
            
            id_completo = raw_id_str
            
            match_id = re.search(r'^(\d+)', raw_id_str)
            if match_id:
                prod_id = match_id.group(1)
            else:
                try:
                    val_float = float(raw_id)
                    prod_id = str(int(val_float)) if val_float.is_integer() else raw_id_str
                except (ValueError, TypeError):
                    prod_id = raw_id_str
            
            if not prod_id or prod_id.lower() == 'nan':
                continue
            
            col_precio = None
            for posible_col in ['PRECIO', 'Precio', 'precio']:
                if posible_col in df.columns:
                    col_precio = posible_col
                    break

            precio = float(row[col_precio]) if col_precio and not pd.isna(row[col_precio]) else 0.0
            
            stock_tallas = {}
            for col in df.columns:
                col_upper = str(col).strip().upper()
                if col_upper.startswith('STOCK') or col_upper == 'TALLAS DISPONIBLES' or col_upper == 'TALLAS' or col_upper == 'TAMAÑO':
                    tallas_str = str(row[col])
                    if tallas_str and tallas_str != 'nan':
                        for t in tallas_str.replace(" ", "").split("-"):
                            if t:
                                stock_tallas[t] = 1

            archivos_encontrados = []
            if os.path.exists(carpeta):
                for archivo in os.listdir(carpeta):
                    ext = archivo.split('.')[-1].lower()
                    if ext in extensiones_validas:
                        nombre_base = os.path.splitext(archivo)[0]
                        
                        # Lógica inteligente de coincidencia para imágenes con letras (ej. 199A)
                        id_completo_str = id_completo.strip().lower()
                        tiene_letra = bool(re.search(r'[a-z]', id_completo_str))

                        es_match = False
                        if prefijo == "dijes_tous":
                            id_limpio = re.sub(r'[\s\-]+', '', id_completo_str)
                            archivo_limpio = re.sub(r'[\s_\-]+', '', nombre_base).lower()
                            if id_limpio in archivo_limpio and archivo_limpio.startswith(prefijo.replace("_", "")):
                                es_match = True
                        else:
                            if tiene_letra:
                                if id_completo_str in nombre_base.lower():
                                    es_match = True
                            else:
                                numeros_extra = re.findall(r'\d+', nombre_base)
                                if numeros_extra and numeros_extra[0] == prod_id:
                                    sufijo_despues = nombre_base.lower().split(numeros_extra[0])
                                    if not (sufijo_despues and len(sufijo_despues[-1]) > 0 and sufijo_despues[-1][0].isalpha()):
                                        es_match = True
                                elif f"_{prod_id}_" in nombre_base or nombre_base.startswith(f"{prod_id}_") or f"_{prod_id}" in nombre_base:
                                    es_match = True

                        if es_match:
                            numeros_extra = re.findall(r'\d+', nombre_base)
                            tupla_orden = tuple([int(n) for n in numeros_extra[1:]]) if len(numeros_extra) > 1 else (0,)
                            tipo_media = "video" if ext in ('mp4', 'mov', 'webm') else "imagen"
                            archivos_encontrados.append({
                                "archivo": archivo,
                                "tupla_orden": tupla_orden,
                                "tipo": tipo_media,
                                "ruta": f"{carpeta}/{archivo}"
                            })

            archivos_encontrados = sorted(archivos_encontrados, key=lambda x: x['tupla_orden'])

            galeria_items = []
            for item in archivos_encontrados:
                galeria_items.append({"tipo": item["tipo"], "url": item["ruta"]})

            if not galeria_items:
                imagen_principal = f"{carpeta}/{prefijo}_{id_completo}.jpg"
                galeria_items = [{"tipo": "imagen", "url": imagen_principal}]
            else:
                imagen_principal = galeria_items[0]["url"]

            producto_obj = {
                "id": id_completo,
                "categoria": cat,
                "precio": precio,
                "imagen": imagen_principal,
                "stockTallas": stock_tallas,
                "galeria": galeria_items
            }
            productos_lista.append(producto_obj)

        contenido_js = f"const {var_name} = {json.dumps(productos_lista, indent=4, ensure_ascii=False)};"
        with open(js_path, "w", encoding="utf-8") as f:
            f.write(contenido_js)

        print(f"✅ Archivo {js_path} actualizado correctamente con {len(productos_lista)} productos.")

    print("\n🎉 ¡Proceso completo de actualización finalizado!")

if __name__ == "__main__":
    actualizar_todo()
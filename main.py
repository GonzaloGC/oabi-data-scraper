import requests
import pandas as pd
import time
from config import URL_API, MY_COOKIE, USER_AGENT, CSRF_TOKEN # Importamos la config segura

def fetch_oabi_data():
    # Headers simulando ser el navegador
    headers = {
        "User-Agent": USER_AGENT,
        "Cookie": MY_COOKIE,
        "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
        "X-Requested-With": "XMLHttpRequest", # Clave para que el server sepa que es AJAX
        "X-Csrf-Token": CSRF_TOKEN
    }

    # El payload inicial (lo que viste en la pestaña Payload)
    # AJUSTA los nombres de las keys si en tu DevTools salen distintos
    payload = {
        "draw": "2",
        "start": 0,
        "length": 100, # Traeremos de 100 en 100
        "search[value]": "",
        # Busca en tu Payload cuál columna corresponde al ID Solicitante (ej. columns[5])
        "columns[5][data]": "solicitanteId",
        "columns[5][search][value]": "101" 
    }

    all_records = []
    total_records = 2822 # Total que sabemos que existe
    fetched_count = 0
    page = 1

    print("🚀 Iniciando scraping...")

    while fetched_count < total_records:
        payload["start"] = fetched_count # Actualizamos el offset
        
        try:
            # Petición POST (similar a axios.post)
            response = requests.post(URL_API, headers=headers, data=payload)
            
            if response.status_code == 200:
                json_data = response.json()
                
                # Accedemos a la data (generalmente bajo la key "data")
                data_chunk = json_data.get("data", [])
                
                if not data_chunk:
                    print("⚠️ No llegaron más datos. Terminando.")
                    break
                
                all_records.extend(data_chunk)
                fetched_count += len(data_chunk)
                print(f"✅ Página {page}: {len(data_chunk)} registros (Total: {fetched_count}/{total_records})")
                
                page += 1
                time.sleep(1) # Pausa de cortesía
            else:
                print(f"❌ Error {response.status_code}: {response.text}")
                break
                
        except Exception as e:
            print(f"❌ Error de conexión: {e}")
            break

    # Guardar a Excel
    if all_records:
        print("💾 Guardando archivo Excel...")
        df = pd.DataFrame(all_records)
        df.to_excel("reporte_oabi.xlsx", index=False)
        print("🎉 ¡Listo! Revisa el archivo 'reporte_oabi.xlsx'")
    else:
        print("No se obtuvieron datos.")

if __name__ == "__main__":
    fetch_oabi_data()
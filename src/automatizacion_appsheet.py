import time
import pandas as pd
import numpy as np

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.chrome.options import Options

from webdriver_manager.chrome import ChromeDriverManager

from openpyxl import load_workbook
from openpyxl.styles import PatternFill


 
# CONFIGURACIÓN DEL NAVEGADOR
 

options = Options()
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

wait = WebDriverWait(driver, 15)


 
# URL DE LA APLICACIÓN
 

url = "https://www.appsheet.com/start/XXXXXXXX"

print("Abriendo aplicación...")
driver.get(url)


 
# CREDENCIALES (DEMO)
 

usuario_microsoft = "usuario_demo"
clave_microsoft = "password_demo"


 
# INICIO DE SESIÓN
 

try:

    # Seleccionar login con Microsoft
    wait.until(
        EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Microsoft')]"))
    ).click()

    # Ingresar usuario
    wait.until(
        EC.presence_of_element_located((By.NAME, "loginfmt"))
    ).send_keys(usuario_microsoft)

    driver.find_element(By.ID, "idSIButton9").click()

    # Ingresar contraseña
    wait.until(
        EC.presence_of_element_located((By.NAME, "passwd"))
    ).send_keys(clave_microsoft)

except WebDriverException as e:
    print("Error durante el login:", e)


 
# CARGAR ARCHIVO EXCEL
 

excel_path = "data/proveedores_ejemplo.xlsx"

df = pd.read_excel(excel_path)

wb = load_workbook(excel_path)
ws = wb.active

amarillo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")


 
# ESPERAR BOTÓN CREAR
 

print("Esperando botón CREAR...")

wait.until(
    EC.presence_of_element_located((By.XPATH, "//button[contains(., 'CREAR')]"))
)


 
# PROCESAR REGISTROS
 

for i, row in df.iterrows():

    try:

        # Abrir formulario
        crear_btn = driver.find_element(By.XPATH, "//button[contains(., 'CREAR')]")
        crear_btn.click()

        time.sleep(5)

        # Llenar campos
        driver.find_element(
            By.XPATH, "//input[@aria-label='NOMBRE O RAZÓN SOCIAL']"
        ).send_keys(str(row["Nombre"]))

        driver.find_element(
            By.XPATH, "//input[@aria-label='NIT']"
        ).send_keys(str(row["NIT"]))

        direccion_input = driver.find_element(
            By.XPATH, "//input[contains(@class, 'InputWithAutocomplete__input')]"
        )

        direccion_input.send_keys(str(row["Direccion"]))

        # Guardar registro
        guardar_btn = driver.find_element(
            By.XPATH, "//button[contains(., 'Guardar')]"
        )

        guardar_btn.click()

        # Marcar fila procesada en Excel
        excel_row = i + 2
        ws[f"A{excel_row}"].fill = amarillo

        wb.save(excel_path)

        print(f"Registro procesado: fila {excel_row}")

        time.sleep(5)

    except WebDriverException as e:

        print("Error:", e)
        input("Presiona ENTER para continuar...")


print("Proceso finalizado.")

# driver.quit()
import pandas as pd
from datetime import datetime
import smtplib
import zipfile  # <-- Para comprimir el archivo adjunto que se enviará
import os
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv


# =====================================================================
# 1. CARGA Y LIMPIEZA DE DATOS (DATA WRANGLING)
# =====================================================================

df2 = pd.read_csv('online_retail.csv')

df2.columns = (
    df2.columns
        .str.strip()
        .str.lower()
)

df2 = df2.rename(columns={
            'invoiceno': 'invoice_no',
            'stockcode': 'stock_code',
            'invoicedate': 'invoice_date',
            'unitprice': 'unit_price',
            'customerid': 'customer_id'
        })

df2 = (
    df2
    .assign(
        description=lambda d: (
            d['description']
                .fillna('RETROSPOT TEA SET CERAMIC 11 PC')
                .str.replace('amazon', 'RETROSPOT TEA SET CERAMIC 11 PC', case=False)
        )
    )
            
    .assign(
        invoice_date=lambda d: pd.to_datetime(d['invoice_date'], errors='coerce'),
        customer_id=lambda d: d['customer_id'].astype('Int64'),
        total_sale=lambda d: d['quantity'] * d['unit_price'],
        year=lambda d: d['invoice_date'].dt.year,
        month=lambda d: d['invoice_date'].dt.month
        )
    .loc[:, ['invoice_no', 'stock_code','customer_id',
        'invoice_date', 'year',  'month', 'country',
        'description', 'quantity', 'unit_price',
        'total_sale']]
)


# =====================================================================
# 2. ANÁLISIS ESTADÍSTICO Y INSIGHTS DE NEGOCIO
# =====================================================================

# mvc significa "mayores ventas clientes"

# 
mvc = df2[df2['quantity'] > 0].copy()
mvc = (
    mvc
    .groupby(['customer_id', 'country'])[['total_sale', 'description']]
        .agg({
            'total_sale': 'sum',
            'description': 'count'
        })
        .sort_values(by='total_sale', ascending=False)
        .reset_index()
        .rename(columns={
            'description': 'total_description'
        })
)

# mvc['pct_sale_acum'] = (mvc['total_sale'].cumsum() / mvc['total_sale'].sum()) * 100  --> para extraer el porcentaje acumulativo 
mvc['pct'] = (mvc['total_sale'] / mvc['total_sale'].sum()) * 100   # --> para extraer el porcentje que representa cada cliente
mvc['pct_acum'] = mvc['pct'].cumsum()
# print(mvc.head(10))


# A TRAVÉS DEL CUARTIL VEMOS QUE EL 1% DEL TOTAL DE CLIENTES QUE PUDIRAN SER "MAYORISTAS"
p99 = mvc['total_sale'].quantile(0.99)
# print(f'El percentil 99 es: {p99}')



# PROMEDIO DE VENTAS POR FACTURA (TICKET)
ticket = df2[df2['quantity'] > 0]
ticket_avg = (
    ticket
    .groupby('invoice_no')['total_sale']
        .sum()
        .mean()
)
# print(f'El ticket promedio por factura es: {ticket_avg}')


# =====================================================================
# 3. GENERACIÓN DE REPORTES Y AUTOMATIZACIÓN (para enviar por correo)
# =====================================================================

carpeta_actual = os.path.dirname(os.path.abspath(__file__)) if '__file__' in locals() else os.getcwd()
ruta_env = os.path.join(carpeta_actual, '.env')

load_dotenv(dotenv_path=ruta_env)

reporte_excel = os.path.join(carpeta_actual, 'mvc_report.xlsx')
reporte_zip = os.path.join(carpeta_actual, 'mvc_report.zip')

# === 1. GENERAR EL EXCEL PARA EL CORREO ===
mvc.to_excel(reporte_excel, index=False)
print('Excel generado con éxito para envío de correo')


# === 2. Comprimir el archivo Excel en un archivo ZIP ===
with zipfile.ZipFile(reporte_zip, 'w', zipfile.ZIP_DEFLATED) as zipf:
    # Para insertar el archivo excel dentro del zip con un nombre limpio
    zipf.write(reporte_excel, arcname='mvc_report.xlsx')
print('Archivo comprimido en ZIP correctamente.')


# === 3. SCRIPT DE ENVÍO POR CORREO ===
remitente = os.getenv('REMITENTE_EMAIL')
password_application = os.getenv('REMITENTE_PASSWORD')
destinatario = os.getenv('DESTINATARIO_EMAIL')

print(f"-> Remitente detectado: {remitente}")
print(f"-> ¿Se detectó contraseña?: {'SÍ' if password_application else 'NO, ESTÁ VACÍA'}")

msg = MIMEMultipart()
msg['From'] = remitente
msg['To'] = destinatario
msg['Subject'] = f"Retail Report Per Country - {datetime.now().strftime('%d/%m/%Y')}"

cuerpo = 'Hola, se adjuntó el reporte procesado automáticamente.'
msg.attach(MIMEText(cuerpo, 'plain'))

# Adjuntar el archivo que acabamos de crear
with open(reporte_zip, 'rb') as f:
    adjunto = MIMEBase('application', 'zip')
    adjunto.set_payload(f.read())

# Codificamos en base64 para que no se corrompa en el envío
encoders.encode_base64(adjunto)

# Se indica que el archivo adjunto que verá el usuario final es un .zip
adjunto.add_header('Content-Disposition', 'attachment', filename='mvc_report.zip')
msg.attach(adjunto)


try:
    with smtplib.SMTP('smtp.gmail.com', 587) as servidor:
        servidor.starttls()
        servidor.login(remitente, password_application)
        servidor.send_message(msg)
    print('¡Proceso completo y correo enviado exitosamente!')
except Exception as e:
    print(f'Error al enviar correo: {e}')

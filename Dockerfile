# Usar una imagen base oficial de Python ligera
FROM python:3.12-slim

# Establecer directorio de trabajo
WORKDIR /app

# Evitar que Python genere archivos .pyc y buffer de salida
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

# Instalar dependencias del sistema necesarias (si las hay)
# Para psycopg2-binary no suele hacer falta nada extra en slim, 
# pero si usáramos psycopg2 normal necesitaríamos libpq-dev gcc.
RUN apt-get update && apt-get install -y --no-install-recommends \
    build-essential \
    && rm -rf /var/lib/apt/lists/*

# Copiar requirements e instalar dependencias
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copiar el resto del código
COPY . .

# Exponer el puerto (Render usa la variable PORT, por defecto 10000, pero uvicorn lo maneja)
EXPOSE 8000

# Comando para ejecutar la aplicación
# Usamos la variable de entorno PORT si existe, sino 8000
CMD ["sh", "-c", "uvicorn main:app --host 0.0.0.0 --port ${PORT:-8000}"]

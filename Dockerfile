# Use a lightweight Python Linux image
FROM python:3.11-slim

# 1. Install LibreOffice and Java
RUN apt-get update && apt-get install -y \
    libreoffice \
    default-jre \
    fontconfig \
    && rm -rf /var/lib/apt/lists/*

# 2. Set working directory
WORKDIR /app

# 3. COPY YOUR LOCAL FONTS to the system font directory
# This takes the files you put in solar-app/fonts/ and installs them on the server
COPY fonts/ /usr/share/fonts/truetype/custom/

# 4. Refresh the Font Cache so LibreOffice finds them
RUN fc-cache -f -v

# 5. Install Python dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 6. Copy the rest of the application code
COPY . .

# 7. Start the server
CMD ["gunicorn", "app:app", "--bind", "0.0.0.0:10000", "--workers", "1", "--threads", "8", "--timeout", "600"]
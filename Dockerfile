FROM python:3.11-slim

# Çalışma dizini
WORKDIR /app

# Google Chrome yerine Chromium yükle
RUN apt-get update && apt-get install -y chromium chromium-driver

    
COPY . .

RUN pip3 install -r requirements.txt
    


# Script'i default olarak çalıştır
CMD ["python3", "test_reklam.py"]

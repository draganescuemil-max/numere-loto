# Ghid de Deployment - Aplicație Numere Loto

## Opțiuni pentru Acces din Internet

### Opțiunea 1: Folosind ngrok (Cel mai rapid - Recomandat pentru testare)

1. **Descarcă ngrok:**
   - Mergi pe https://ngrok.com/download
   - Descarcă versiunea pentru Windows
   - Extrage fișierul ngrok.exe în folderul proiectului

2. **Pornește aplicația Flask:**
   ```powershell
   python app.py
   ```

3. **În alt terminal, pornește ngrok:**
   ```powershell
   ngrok http 7150
   ```

4. **Accesează URL-ul public:**
   - ngrok va afișa un URL public (ex: https://abc123.ngrok.io)
   - Folosește acest URL pentru a accesa aplicația din orice loc

**Notă:** Versiunea gratuită ngrok oferă URL-uri temporare care se schimbă la fiecare restart.

---

### Opțiunea 2: Folosind Render.com (Gratuit, Permanent)

1. **Creează cont pe Render.com:**
   - Mergi pe https://render.com și creează un cont gratuit

2. **Pregătește proiectul:**
   - Proiectul este deja pregătit cu Procfile și requirements.txt
   - Asigură-te că ai un repository Git (GitHub, GitLab, etc.)

3. **Deploy pe Render:**
   - Click pe "New +" → "Web Service"
   - Conectează repository-ul tău
   - Setări:
     - Build Command: `pip install -r requirements.txt && python init_db.py`
     - Start Command: `gunicorn app:app`
     - Instance Type: Free

4. **Variabile de mediu:**
   - Adaugă `FLASK_ENV=production`

---

### Opțiunea 3: Folosind Railway.app (Gratuit, Simplu)

1. **Creează cont pe Railway.app:**
   - Mergi pe https://railway.app

2. **Deploy direct:**
   - Click "New Project" → "Deploy from GitHub repo"
   - Selectează repository-ul
   - Railway va detecta automat că este o aplicație Flask

---

### Opțiunea 4: Port Forwarding pe Router (Pentru acces permanent de acasă)

1. **Găsește IP-ul local:**
   ```powershell
   ipconfig
   ```
   - Notează "IPv4 Address" (ex: 192.168.1.10)

2. **Configurează Port Forwarding pe router:**
   - Accesează routerul (de obicei 192.168.1.1)
   - Găsește secțiunea "Port Forwarding" sau "Virtual Server"
   - Adaugă regulă:
     - External Port: 80 (sau alt port)
     - Internal Port: 7150
     - Internal IP: IP-ul tău local (ex: 192.168.1.10)
     - Protocol: TCP

3. **Găsește IP-ul public:**
   - Mergi pe https://whatismyipaddress.com
   - Notează IP-ul public

4. **Accesează aplicația:**
   - http://[IP-PUBLIC]:80

**Notă:** Această metodă necesită IP public static sau serviciu Dynamic DNS.

---

## Pornire Rapidă (Local)

```powershell
# Instalează dependențele
pip install -r requirements.txt

# Inițializează baza de date
python init_db.py

# Pornește aplicația
python app.py
```

Aplicația va fi disponibilă la: http://localhost:7150

**Parola de login:** janluke71!

---

## Notă Importantă

Pentru deployment în producție, consideră:
- Schimbă `app.secret_key` din app.py cu o valoare secretă
- Schimbă parola de login
- Folosește HTTPS pentru securitate
- Configurează backup pentru baza de date

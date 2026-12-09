# Masivos — Gestor de Envíos Masivos de Correo

Aplicación de escritorio en Python para el envío automatizado y personalizado de correos masivos a partir de plantillas JSON.

> **Categoría:** Automatización de Comunicación · Escritorio Windows  
> **Stack principal:** Python 3 · SMTP / Email · JSON · PyInstaller  
> **Autor:** Daniel San Miguel López  
> **Portfolio:** https://danielsanmiguel.vercel.app

---

## 1. Funcionalidades principales

1. **Envíos personalizados por lotes:**
   - Lectura de destinatarios y plantillas configurables desde `plantilla_email.json`.
   - Control de envíos masivos con empaquetado standalone mediante `Masivos.spec`.

---

## 2. Arquitectura del repositorio

```text
Masivos/
├── .gitignore
├── Masivos.py
├── Masivos.spec
└── plantilla_email.json
```

---

## 3. Puesta en marcha

```bash
# Clonar el repositorio
git clone https://github.com/Dvni9/Masivos.git
cd Masivos

# Ejecutar
python Masivos.py
```

### Compilación de ejecutable

```bash
pyinstaller Masivos.spec
```

---

## 4. Tecnologías utilizadas

| Capa | Tecnología | Uso |
|---|---|---|
| Lenguaje | Python 3 | Motor de envío masivo |
| Plantillas | JSON | Configuración de asuntos y cuerpos |
| Empaquetado | PyInstaller | Ejecutable para Windows |

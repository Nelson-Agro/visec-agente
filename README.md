# Agente VISEC — Nelson Agro

Recorre VISEC (carne.visec.com.ar) con cada cuenta (JSN y ESM) y, para cada RENSPA:

1. Entra a **Mi perfil**.
2. Abre **Historial de validaciones**.
3. Aprieta la **primera lupa** (Detalles de validación) y guarda el informe de análisis:
   datos de texto, captura del informe y los mapas 2020 y actual.
   Si la primera lupa todavía dice *"en proceso de carga"*, usa la siguiente
   (el último informe completo) y lo anota en la planilla.
4. Arma la planilla **`Analisis_VISEC_RENSPA_FECHA.xlsx`** con todos los RENSPA de
   todas las cuentas, en la carpeta **VISEC** (dentro de PUBLICA).

**Solo lectura:** nunca toca "Eliminar perfil", "Solicitar modificación del polígono"
ni ningún botón que cambie datos en VISEC.

## Archivos

| Archivo | Para qué sirve |
|---|---|
| `agente_visec.py` | Recorre VISEC y guarda los informes |
| `planilla_visec.py` | Arma la planilla Excel (hojas *Resumen* y *Analisis por RENSPA*) |
| `.env.example` | Plantilla de configuración (usuarios, contraseñas, carpeta de salida) |
| `ejecutar_agente.bat` | Doble clic para correrlo en Windows |
| `ejecutar_agente.command` | Doble clic para correrlo en Mac |

## Instalación (una sola vez)

1. **Instalá Python** desde <https://www.python.org/downloads/>. En Windows marcá
   **"Add python.exe to PATH"**.
2. **Descargá el repositorio**: en GitHub → botón verde **Code** → **Download ZIP**,
   y descomprimilo (o `git clone`).
3. **Creá el `.env`**: copiá `.env.example` como `.env` y completá usuario y
   contraseña de JSN y ESM.
4. **Elegí la carpeta de salida**: en `CARPETA_VISEC` poné la ruta de
   `Publica\VISEC` en tu Google Drive para escritorio (por ejemplo
   `G:\Mi unidad\Publica\VISEC`; fijate la letra y el nombre exactos en el Explorador).
   Así la planilla queda directamente en la carpeta compartida.
5. **Doble clic en `ejecutar_agente.bat`**. La primera vez instala todo
   (librerías y el navegador Chromium); tarda unos minutos.

## Qué genera

```
Publica\VISEC\
├── Analisis_VISEC_RENSPA_2026-11-30.xlsx
└── informes\2026-11-30\
    ├── datos_visec.json
    ├── JSN\  01.128.0.00486_06_informe.png, _mapa_2020.png, _mapa_actual.png ...
    └── ESM\  ...
```

## Opciones

- Una sola cuenta: `ejecutar_agente.bat --cuenta ESM`
- Agregar otra cuenta: sumala en `CUENTAS=JSN,ESM,NUEVA` y agregá
  `NUEVA_USUARIO` y `NUEVA_CLAVE`.
- Sin ver el navegador: `HEADLESS=True`.

## Si algo falla

| Síntoma | Qué hacer |
|---|---|
| "No se pudo ingresar" | Revisá usuario/contraseña en `.env`. |
| Un RENSPA queda en "ERROR" | Volvé a correr; VISEC a veces tarda en responder. |
| Falló la instalación | Borrá la carpeta `venv` y volvé a ejecutar el `.bat`. |
| VISEC cambió la pantalla | Los selectores están en `agente_visec.py` (`#Input_Username`, `a[title="Historial de validaciones"]`, `a[title="Detalles de validación"]`, `.modal.show`). |

## Seguridad

El archivo `.env` tiene las contraseñas: **no lo subas a GitHub** (ya está en
`.gitignore`) ni lo compartas.

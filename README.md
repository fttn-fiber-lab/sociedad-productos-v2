# Sociedad Gastronómica · Web de productos v2

## Incluye
- Alta de productos
- Edición de productos
- Borrado de productos
- Login con sesión
- Gestión de usuarios
- Roles (`admin` y `editor`)
- Activar/desactivar usuarios
- Cambio de contraseña de usuarios
- Familias predefinidas en desplegable
- Búsqueda por texto
- Filtro por familia
- Ordenación por nombre, precio o recientes
- Logo integrado
- Guardado real de imágenes en carpeta `uploads/`
- Persistencia de datos en `data/products.json`
- Usuarios guardados en `data/users.json`
- Exportación a Excel (`.xls`) con formato legible

## Arranque
```bash
python3 app.py
```

Después abre:
```text
http://127.0.0.1:8766
```

## Credenciales iniciales
En el primer arranque se crea un admin automáticamente y se guarda en:

```text
data/initial_admin_credentials.txt
```

Entra con esas credenciales y cambia la contraseña cuanto antes.

## Estructura
- `app.py` → servidor web y API
- `static/index.html` → interfaz
- `static/logo.svg` → logo
- `uploads/` → imágenes subidas
- `data/products.json` → datos guardados
- `data/users.json` → usuarios
- `data/initial_admin_credentials.txt` → credenciales iniciales del admin

## Nota
El Excel exporta los datos y la ruta de la imagen. Si luego quieres, te hago una v3 con:
- incrustar miniaturas dentro del Excel real `.xlsx`
- login de usuarios
- base de datos SQLite
- categorías editables desde la propia web

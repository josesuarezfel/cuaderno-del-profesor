# Cuaderno del Profesor

Aplicación de escritorio moderna para Windows 11 (CustomTkinter + OpenPyXL) pensada para gestionar calificaciones por asignatura, ponderaciones parciales o completas y exportación directa a Excel con fórmulas nativas.

## Características principales

- **Diseño moderno Windows 11 / Fluent**: modo Claro por defecto y modo Oscuro (`☾` / `☀`).
- **Tarjetas KPI en vivo**: alumnos, media de clase, aprobados con porcentaje y barra de progreso, y peso configurado (`Completa` / `Parcial` / `Excede`).
- **Tabla ágil tipo Excel**: navegación con `Enter` / `↑` / `↓`, renombrado con doble clic, buscador instantáneo, scroll vertical y horizontal automáticos y guardado rápido con `Ctrl+S`.
- **100 % compatible con Excel**: genera archivos `.xlsx` con formato limpio y fórmulas nativas (`SUMPRODUCT` / `IF`).
- **Actualizaciones automáticas**: comprueba nuevas versiones en GitHub Releases y actualiza el ejecutable en un clic sin tocar la carpeta `Asignaturas_Excel`.

## Instalación rápida

1. Descarga `Cuaderno_Profesor.exe` desde la última [Release](https://github.com/josesuarezfel/cuaderno-del-profesor/releases/latest) y colócalo en una carpeta fija (por ejemplo, `Documentos\Cuaderno_Profesor`), o descarga el ZIP y ejecuta `INSTALAR.bat`.
2. Al abrir el programa, tus archivos Excel se guardarán localmente en `Asignaturas_Excel`.

## Publicar una nueva actualización

1. Sube `APP_VERSION` en `gestor_notas.py` (por ejemplo, de `"1.0.0"` a `"1.1.0"`).
2. Haz commit y crea un tag con la nueva versión:
   ```bash
   git add .
   git commit -m "Mejoras v1.1.0"
   git tag v1.1.0
   git push origin main --tags
   ```
3. GitHub Actions compilará automáticamente `Cuaderno_Profesor.exe` y publicará la Release. Todos los usuarios recibirán el aviso de actualización al abrir la app.

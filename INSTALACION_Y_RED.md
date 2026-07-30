# Instalacion, red y actualizaciones

## Instalador

1. Instala Inno Setup 6 en la computadora donde compilas.
2. Ejecuta:

```powershell
.\build_installer.ps1
```

El instalador queda en:

```text
installer_output\Setup_MGA_Mantenimiento_1.3.9.exe
```

La version actual del instalador debe quedar como `1.3.9`.

## Base compartida en red

En una computadora servidor o carpeta compartida crea una ruta como:

```text
\\SERVIDOR\MGA_Mantenimiento\mga_mantenimiento.db
```

La carpeta debe tener permisos de lectura y escritura para las computadoras que capturan informacion.

En cada computadora cliente:

1. Abre MGA Mantenimiento.
2. Entra al boton `Red`.
3. En `Base de datos`, selecciona la ruta compartida.
4. Guarda y reinicia el programa.

## Actualizador automatico

En una carpeta compartida de actualizaciones coloca:

```text
\\SERVIDOR\MGA_Updates\version.json
\\SERVIDOR\MGA_Updates\Setup_MGA_Mantenimiento_1.3.9.exe
```

En cada cliente:

1. Boton `Red`.
2. En `Manifiesto de actualizacion`, selecciona:

```text
\\SERVIDOR\MGA_Updates\version.json
```

Cuando publiques una version nueva:

1. Cambia `APP_VERSION` en `app.py`.
2. Cambia `MyAppVersion` en `installer\MGA_Mantenimiento.iss`.
3. Genera el instalador con `build_installer.ps1`.
4. Copia el instalador nuevo a la carpeta de actualizaciones.
5. Actualiza `version.json` con la version nueva y el nombre del instalador.

Los clientes usan el boton `Actualizar` para descargar y ejecutar la version nueva.

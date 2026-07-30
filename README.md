# MGA Mantenimiento

Aplicacion de escritorio para captura de horometros, fallas, desgastes, aceites, KPI y programacion de mantenimientos preventivos por horometro para maquinaria pesada interior mina.

## Ejecutar en desarrollo

```powershell
python -m pip install -r requirements.txt
python app.py
```

## Importar el Excel actual

```powershell
python app.py --import-excel "C:\xampp\htdocs\reportes kpi\Reporte Diario de KPI's Mantenimiento Providencia Mayo 2026.xlsm"
```

En el ejecutable instalado, la informacion se guarda por defecto en `C:\ProgramData\MGA Mantenimiento\mga_mantenimiento.db`.
Desde el boton `Red` se puede cambiar a una base compartida en red.

## Generar ejecutable instalable

```powershell
.\build_exe.ps1
```

El ejecutable queda en `dist\MGA_Mantenimiento.exe`. Para distribuirlo en otra PC, usa el instalador generado con `build_installer.ps1` o copia el ejecutable actualizado de `dist`.

## Reportes

Desde la aplicacion puedes exportar:

- Excel `.xlsx` con KPI, capturas y preventivos.
- PDF con resumen de KPI y servicios proximos.
- PDF en formato semanal tipo tablero para Barrenacion, Rezagado o todos los equipos.
- PowerPoint mensual con KPI, aceites, diesel y vida util de llantas. La plantilla mensual queda incluida en el ejecutable.

## Campos incluidos

- Horometro inicial y final.
- Horas trabajadas, MP, MC y Stand By.
- Numero de paradas.
- Litros de aceite.
- Falla, desgaste, estatus y observaciones.
- Preventivos por componente con intervalo configurable.
- Vista `Formato KPI` con tarjetas, grafica y tabla semanal alimentada por capturas de horometro.
- Vista `Bitacora equipos` con historial de capturas, horometros y detalle por componente.
- Encabezado con logo MGA y boton de salida.
- Modulo `Llantas` para controlar serie, equipo, posicion, horometro de montaje, vida objetivo, piso, presion, estatus e historial de inspecciones/movimientos.
- Exportacion Excel con hojas `Llantas` e `Historial Llantas`.
- Configuracion de red para usar una base compartida en LAN.
- Actualizador automatico mediante archivo `version.json` en carpeta compartida o URL.

## Instalacion en red y actualizaciones

Consulta [INSTALACION_Y_RED.md](INSTALACION_Y_RED.md) para generar instalador, configurar una base compartida y publicar actualizaciones.

## App movil offline

Se agrego una app movil ligera para captura en campo con funcionamiento offline, evidencias fotograficas y sincronizacion contra la base central cuando vuelve la red.

```powershell
.\start_mobile_server.ps1
```

Consulta [APP_MOVIL_OFFLINE.md](APP_MOVIL_OFFLINE.md) para el flujo de uso.

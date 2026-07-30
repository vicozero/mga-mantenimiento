# App movil offline MGA

Esta mejora agrega una app movil de captura en campo y mantiene `MGA Mantenimiento` como sistema central de bitacora, reportes y administracion.

## Iniciar servidor central

En la computadora donde esta la base central ejecuta:

```powershell
.\start_mobile_server.ps1
```

La ventana mostrara dos URLs:

- `http://127.0.0.1:8765` para probar en la misma computadora.
- `http://IP_DE_LA_PC:8765` para abrir desde celulares conectados al mismo WiFi.

Deja esa ventana abierta mientras se capturan o sincronizan datos.

## Uso en celular

1. Conecta el celular al mismo WiFi que la computadora central.
2. Abre el programa `MGA Mantenimiento` en la computadora central. El servidor movil se inicia automaticamente.
3. Abre el APK en el celular. La app buscara el programa automaticamente en la red local.
4. Captura usuario, equipo, componente, horometros, aceites, falla, detalles y fotos.
5. Presiona `Guardar captura offline`.
6. Si hay conexion con el servidor, presiona `Sincronizar`. Si no hay conexion, la captura queda pendiente en el celular.

Cuando vuelva la senal o el WiFi, la app intenta sincronizar automaticamente. Tambien puedes usar el boton `Sincronizar`.

## Donde queda la informacion

- Las capturas se insertan en la tabla normal `capture`, por eso aparecen en bitacora, historial, KPI y reportes.
- Las fotos se guardan en `Evidencias_moviles`, dentro de la carpeta de datos de la app.
- La tabla `mobile_sync_log` evita duplicar capturas si el celular reintenta el envio.
- La tabla `capture_evidence` relaciona cada foto con la captura central.

## Nota importante

Para instalarla como PWA completa y abrirla aunque el navegador haya cerrado totalmente, el navegador puede exigir HTTPS. En red local por HTTP, la captura offline funciona despues de abrir la app, pero algunos celulares no permitiran instalarla como app completa. Si se necesita instalacion formal en Android, el siguiente paso es empaquetarla como APK con Capacitor usando esta misma pantalla y API.

## APK Android

El proyecto incluye configuracion Capacitor para generar APK.

Requisitos de compilacion:

- Android Studio con Android SDK instalado.
- JDK 17.
- Variable `ANDROID_HOME` o `ANDROID_SDK_ROOT` apuntando al SDK.

Para generar APK:

```powershell
npm.cmd install
npx.cmd cap add android
.\build_apk.ps1
```

El APK debug queda en:

```text
installer_output\MGA_Captura_Movil_debug.apk
```

Para generar APK firmado de produccion:

```powershell
.\build_release_apk.ps1
```

El APK firmado queda en:

```text
installer_output\MGA_Captura_Movil_release.apk
```

El APK busca automaticamente el programa abierto en la PC usando la red WiFi. Si la red bloquea la busqueda, puedes capturar manualmente la URL que muestra el boton `Movil` dentro de MGA Mantenimiento.

Si Windows pregunta por permisos de firewall al abrir MGA Mantenimiento, permite el acceso en redes privadas para que el celular pueda encontrar el programa.

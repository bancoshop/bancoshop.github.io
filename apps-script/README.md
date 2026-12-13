# Apps Script: API para el ecommerce

`Web.gs` es un archivo nuevo para el proyecto de Apps Script de la planilla Banco Shop.
No modifica funciones existentes. Es solo lectura: no escribe en ninguna hoja.

## Instalación (primero en la copia de prueba)

1. En el editor de Apps Script: Archivos → `+` → Secuencia de comandos → nombre `Web`. Pegar el contenido de `Web.gs`.
2. En `Código.gs`, reemplazar la función `doGet` por:

```js
function doGet(e) {
  if (e && e.parameter && e.parameter.action) return apiGet_(e);
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Banco Shop')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
```

3. Guardar. Elegir la función `probarCatalogo` y tocar Ejecutar: el registro tiene que mostrar la cantidad de productos activos.
4. Implementar → Nueva implementación → Aplicación web. Ejecutar como: Yo. Acceso: Cualquier persona.
5. Abrir `<url>/exec?action=catalogo` en el navegador: tiene que devolver un JSON sin costos.

En la planilla real lo hace Martín con Implementar → Gestionar implementaciones → editar la existente → Nueva versión, así la URL del local no cambia.

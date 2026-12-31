# Firma corporativa de Minería Creativa

Complemento de Outlook que inserta la firma corporativa al crear, responder o reenviar un correo.

## Cómo funciona

- El nombre, el cargo y el teléfono móvil se leen del perfil de cada persona en Microsoft Entra ID, con Microsoft Graph y el permiso delegado `User.Read`.
- Este repositorio no contiene datos personales, contraseñas ni secretos, y no deben agregarse.
- GitHub Pages publica los archivos en `https://mineriacreativa.github.io/firma`.

## Tareas habituales

| Tarea | Dónde se hace |
| --- | --- |
| Cambiar un cargo, nombre o teléfono | Perfil del usuario en Entra ID. No se toca este repositorio |
| Agregar una persona | Completar Nombre, Apellidos, Puesto y Teléfono móvil en Entra ID, y asignarle el complemento en Microsoft 365, Configuración, Aplicaciones integradas |
| Cambiar el logo o los íconos | Reemplazar el archivo en `assets/` con el mismo nombre y formato |
| Cambiar el diseño o el código | Editar `fuente/src/commands.js` y volver a generar los archivos |

## Archivos

- `commands.js`: archivo generado. No se edita a mano.
- `commands.html`, `web.js`: páginas que carga Outlook.
- `manifest.xml`: manifiesto cargado en Microsoft 365. Si cambia, hay que actualizarlo también en Aplicaciones integradas.
- `assets/`: imágenes. No borrar `logo.png`, porque lo usan correos ya enviados.
- `fuente/`: código fuente.

El repositorio `mineriacreativa.github.io` contiene el archivo de autorización que exige Outlook clásico para Windows. No debe borrarse.

## Generar los archivos

Requiere Node.js y Python 3. Dentro de `fuente/`:

```
npm install
python3 build.py https://mineriacreativa.github.io/firma
```

Los archivos quedan en `fuente/dist/`. Se copian a la raíz del repositorio, y GitHub Pages los publica.

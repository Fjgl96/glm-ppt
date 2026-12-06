# GLM para PowerPoint
Complemento local para generar un borrador, editar su título y puntos e insertarlo como diapositiva editable. Solo la instrucción escrita en el panel se envía al proveedor.

## Inicio en Windows
Con Node.js 20.6 o posterior y PowerPoint de escritorio con PowerPointApi 1.4, abre PowerShell en esta carpeta y ejecuta:

```powershell
Copy-Item .env.example .env
notepad .env
npm run certs
npm start
```

Completa el modelo, la URL base y la clave de tu proveedor en el archivo de configuración antes de iniciar. En otra terminal de esta carpeta ejecuta `npm run sideload` para cargar el complemento en PowerPoint. El servidor utiliza HTTPS local en el puerto 3011. Puedes mover la carpeta completa a otro proyecto.

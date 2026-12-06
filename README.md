# Sistema local de gestión de trámites — Municipalidad Provincial de Yau

Prototipo web local con Python 3 y SQLite. No requiere instalar paquetes adicionales.

## Iniciar en Windows

1. Abre una terminal en esta carpeta y ejecuta `python app.py`.
2. El sistema abrirá http://127.0.0.1:8000 en el navegador.
3. Los datos se guardan localmente en `tramites.db`; ese archivo se excluye del repositorio.

El prototipo permite registrar expedientes, consultar plazos y riesgo estimado, actualizar estados, ver gráficos por estado/tipo/área, borrar registros y descargar un archivo Excel (.xlsx). También muestra la mediana de días de resolución y el porcentaje de trámites cerrados dentro del plazo. Con al menos ocho trámites cerrados de ambas clases (dentro y fuera de plazo), usa una regresión logística sencilla entrenada localmente; antes de ese umbral muestra una estimación por reglas. Las predicciones son orientativas y no sustituyen decisiones administrativas.

La base de datos `tramites.db` se crea al iniciar la aplicación. Los registros simulados para la demostración deben agregarse localmente y no se incluyen en GitHub.

Para detenerlo, cierra la ventana de la consola. Haz copias de seguridad periódicas de `tramites.db`. Esta versión inicial no incluye autenticación, acceso ciudadano externo, envío real de SMS/correo ni controles de seguridad para despliegue en red. No uses datos personales reales en una demostración abierta.

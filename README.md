# Reporte de Horario Extendido SIARQ

Plantilla para justificar por qué el personal se quedó fuera de la jornada normal.
Calcula horas extendidas y horas hombre, redacta la justificación, genera PDF en hoja carta
y abre el reporte listo para enviar por Gmail, correo o WhatsApp.

Abrir: https://ulises-stack.github.io/horario-extendido-siarq/

El historial se registra en el Google Sheet "Historial Horario Extendido SIARQ" (hojas REPORTES y PERSONAL)
mediante el Apps Script de `apps-script/Code.gs`, publicado como aplicación web solo para cuentas @siarq.com.mx.
Sin conexión, los reportes se guardan en el navegador y se suben solos después.

Si se modifica `Code.gs`, hay que pegarlo en el proyecto de Apps Script y hacer
Implementar > Gestionar implementaciones > Editar > Nueva versión, para conservar la misma URL.

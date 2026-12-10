# Viaje del cliente

Taller de cierre de 60 minutos para 6 a 10 personas por Google Meet. Entre todos construyen en un solo mapa el viaje de un estudiante de Futuros Residentes, califican su curva emocional, votan los puntos de dolor, proponen ideas, eligen y se comprometen.

Pagina: https://xx0and0xx.github.io/cliente_phat/  (respeta las mayusculas y minusculas)
Facilitacion: https://xx0and0xx.github.io/cliente_phat/#facilitar

## Agenda de 60 minutos

| Paso | Minutos | Que pasa |
|---|---|---|
| 1 Bienvenida | 5 | Persona de ejemplo, reglas |
| 2 Crear | 10 | Cada quien crea tarjetas de pasos en el tablero de corcho, con lo que hace, se frustra y se enamora |
| 3 Ordenar | 10 | Entre todos mueven las tarjetas y las unen con hilos segun el orden del viaje |
| 4 Curva | 5 | Calificacion anonima de 1 a 5 por paso, en el orden de los hilos; facilitacion la revela |
| 5 Votacion | 6 | 3 votos anonimos sobre puntos de dolor |
| 6 Ideas | 10 | Los 3 retos mas votados; pregunta "Como podriamos..." e ideas |
| 7 Eleccion | 4 | 1 voto por reto |
| 8 Compromisos | 6 | Lider, primer paso y fecha |
| 9 Cierre | 4 | Resumen y copiar |

El cronometro es una guia: no avanza solo, facilitacion decide cuando pasar de paso.

## Instalacion

1. Crea una hoja de calculo de Google nueva.
2. Extensiones > Apps Script. Pega el contenido de `apps-script/Codigo.gs`.
3. Cambia `CLAVE_FACILITADOR` por tu clave (solo vive en el Apps Script, no en GitHub).
4. Ejecuta la funcion `configurar` una vez y acepta los permisos (crea las pestanas Pasos, Hilos, Notas y demas).
5. Implementar > Nueva implementacion > Aplicacion web. Ejecutar como: yo. Quien tiene acceso: Cualquier usuario.
6. Copia la URL que termina en `/exec` y pegala en `API_URL` dentro de `index.html`.
7. En GitHub: Settings > Pages > Deploy from a branch > main / root.

Si cambias `Codigo.gs` despues: Implementar > Administrar implementaciones > Editar > Nueva version. Al volver a pegar el codigo, vuelve a poner tu clave.

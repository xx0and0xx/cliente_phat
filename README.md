# Viaje del cliente

Taller de cierre de 60 minutos para 6 a 10 personas por Google Meet. Entre todos construyen en un solo mapa el viaje de un estudiante de Futuros Residentes, califican su curva emocional, votan los puntos de dolor, proponen ideas, eligen y se comprometen.

Pagina: https://xx0and0xx.github.io/cliente_phat/  (respeta las mayusculas y minusculas)
Facilitacion: https://xx0and0xx.github.io/cliente_phat/#facilitar

## Agenda de 60 minutos

| Paso | Minutos | Que pasa |
|---|---|---|
| 1 Bienvenida | 5 | Persona de ejemplo, reglas, etapas |
| 2 Mapa | 17 | Cada quien escribe notas: lo que hace, se frustra, se enamora |
| 3 Curva | 5 | Calificacion anonima de 1 a 5 por etapa; facilitacion la revela |
| 4 Votacion | 6 | 3 votos anonimos sobre puntos de dolor |
| 5 Ideas | 12 | Los 3 retos mas votados; pregunta "Como podriamos..." e ideas |
| 6 Eleccion | 5 | 1 voto por reto |
| 7 Compromisos | 7 | Lider, primer paso y fecha |
| 8 Cierre | 3 | Resumen y copiar |

El cronometro es una guia: no avanza solo, facilitacion decide cuando pasar de paso.

## Instalacion

1. Crea una hoja de calculo de Google nueva.
2. Extensiones > Apps Script. Pega el contenido de `apps-script/Codigo.gs`.
3. Cambia `CLAVE_FACILITADOR` por tu clave (solo vive en el Apps Script, no en GitHub).
4. Ejecuta la funcion `configurar` una vez y acepta los permisos.
5. Implementar > Nueva implementacion > Aplicacion web. Ejecutar como: yo. Quien tiene acceso: Cualquier usuario.
6. Copia la URL que termina en `/exec` y pegala en `API_URL` dentro de `index.html`.
7. En GitHub: Settings > Pages > Deploy from a branch > main / root.

Si cambias `Codigo.gs` despues: Implementar > Administrar implementaciones > Editar > Nueva version. Al volver a pegar el codigo, vuelve a poner tu clave.

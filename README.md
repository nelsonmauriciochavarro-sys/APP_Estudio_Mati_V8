# Mati • Estudio (MVP sin servidor) — v3

✅ Ajustes:
- Solo Excel (.xls / .xlsx). CSV eliminado.
- Encabezados tolerantes (Tema/TEMA, tildes, etc.).
- En el cuestionario aparece "Ver explicación" (columna `explicacion`).

Requisitos del Excel:
- Hoja EJERCICIOS: id, tema, tipo, enunciado, opciones, respuesta, explicacion, puntos, dificultad, id_lectura
- Hoja LECTURAS: id_lectura, titulo, texto


## v4 (Gamificación)
- Modo juego: none / hangman / race / battle
- Bloqueo de respuesta al avanzar (evita ensayo y error)


## v5 (Juegos mejorados + UI)
- En modo Hacer (niño), se oculta el menú superior para ganar espacio.
- Layout 2 columnas: pregunta + juego simultáneos.
- Batalla mejorada (héroe tipo Saiyajin + monstruo) con barras de energía y sonidos.
- Carrera con carro visible y avance.
- Ahorcado con figura completa y vidas.


## v6 (Ajustes solicitados)
- Panel del juego más pequeño.
- Ahorcado: escala corregida (muñeco no sobrepasa la soga).
- Carrera: carro opaco, orientación fija hacia la derecha.
- Batalla: sprites retro tipo videojuego (más definidos) en lugar de vectores.
- Tipografías más legibles.


## v7 (Juego arriba + Sprites PNG)
- El juego se muestra arriba (misma zona del cuestionario) para que Mati vea causa/efecto.
- Batalla usa sprites PNG en /assets (hero.png y monster.png) con estética retro.


## v8 (Compacto + pregunta destacada + carro PNG)
- Juego ocupa menos espacio (canvas más bajo).
- Pregunta más destacada y legible.
- Ahorcado reajustado para que el muñeco no supere la soga.
- Carrera usa sprite PNG (assets/car.png).
- Batalla más pequeña para no robar pantalla.

# CLAUDE.md

Contexto para agentes de IA que trabajen en este repositorio. Léelo entero antes
de tocar código: casi todo lo que parece una rareza aquí es una decisión tomada
a propósito, y varias están sostenidas por tests que fallarán si las deshaces
sin darte cuenta.

## Qué es esto

`buzon` es una CLI que lee el correo de **Outlook clásico de escritorio vía
COM**, en Windows. No usa Microsoft Graph, y eso no es un descuido: Graph exige
registrar una aplicación en Azure AD y el consentimiento del administrador del
tenant corporativo, que puede tardar semanas o no llegar nunca. COM lee el
perfil que el usuario ya tiene configurado, sin credenciales nuevas.

El precio aceptado es que solo funciona en Windows y con Outlook clásico (el
Outlook nuevo de la Store no admite COM).

## Las invariantes: qué NO puedes romper

Estas son las reglas que sostienen el proyecto. Cada una tiene un test que la
comprueba. Si tu cambio hace fallar uno de esos tests, **el error es tu cambio**,
no el test.

### 1. El programa no puede enviar, borrar, mover ni modificar correos

Esta es la promesa central, y es verificable, no declarativa:

* `src/buzon/adaptadores/outlook_com.py` es **absolutamente de solo lectura**.
  `tests/test_seguridad.py` recorre su **árbol sintáctico** y falla si aparece
  una llamada a `Send`, `Delete`, `Save`, `Move`, `Copy` o `Display`, o una
  asignación a propiedades del buzón.
* Los borradores viven en un módulo **aparte**
  (`adaptadores/outlook_borradores.py`), único sitio donde `Save()` está
  permitido, con su propio test de AST que sigue prohibiendo `Send`, `Delete`,
  `Move` y `Copy`. La garantía se partió en dos precisamente para no diluirla:
  **crear un borrador sí; enviarlo, nunca.**
* Leer un correo, incluido su cuerpo, no lo marca como leído.

Si alguien te pide "que envíe el correo", eso **cambia la naturaleza del
proyecto**. No lo implementes sin que el dueño lo confirme explícitamente
entendiendo que se pierde la garantía.

### 2. Todo el código está en español

Nombres de módulos, clases, funciones, variables, docstrings, comentarios y
mensajes de error. No es una preferencia estética: es consistencia, y el repo
entero está así. No introduzcas identificadores en inglés.

### 3. La frontera con COM es sagrada

```
cli.py  →  servicio.py  →  protocolo.py — DOS puertos
                              ├─ FuenteDeCorreo ......... lee
                              │    └ adaptadores/outlook_com.py
                              └─ RedactorDeBorradores ... redacta
                                   └ adaptadores/outlook_borradores.py

                              adaptadores/memoria.py  ← implementa los dos, en los tests
                              adaptadores/_comun.py   ← fontanería COM compartida
```

Y dos módulos de **lógica pura** que viven fuera de los adaptadores a propósito,
porque así se prueban sin Outlook: `consulta.py` (el filtro de búsqueda) y
`cita.py` (anteponer tu texto a la cita del hilo).

**Un objeto COM nunca sale de la carpeta `adaptadores/`.** Fuera de ahí solo
circulan los `frozen dataclasses` de `modelos.py`. De esto dependen tres cosas:
los tests corren sin Outlook y en cualquier SO, añadir Graph algún día es
escribir un adaptador en vez de reescribir, y la lógica difícil se puede probar
de verdad.

Si te ves importando `win32com` fuera de `adaptadores/`, párate: el diseño te
está avisando de que la lógica va en otro sitio.

### 4. Los tests corren sin Outlook, en cualquier sistema operativo

`tests/dobles_com.py` imita lo justo del modelo de objetos de Outlook
(colecciones que empiezan en 1, `GetFirst`/`GetNext`, `PropertyAccessor`). Si
añades algo que solo se puede probar con Outlook delante, o lo rediseñas para
que la decisión sea comprobable, o lo dejas sin probar y lo dices.

**Ojo con lo que estos dobles significan:** comprueban que *nuestras reglas*
hacen lo que creemos, no que *Outlook* sea como creemos. Si Outlook cambia de
comportamiento, seguirán tan verdes. Por eso ejecutar contra un buzón real sigue
haciendo falta antes de dar algo por bueno.

## El error recurrente de este proyecto

Vale la pena tenerlo presente porque ya ha aparecido cinco veces:

> **Texto que viene de fuera y acaba interpretándose como sintaxis** — o al
> revés, texto escrito para verse que alguien interpreta.

Las cinco veces:

| Qué pasó | Dónde |
|---|---|
| Un término con comilla simple rompía el filtro DASL (inyección) | `consulta.py` |
| Un asunto con `[/]` rompía el detalle: `rich` lo leía como formato | `presentacion.py` |
| Un adjunto `image (2).png` rompía el enlace de Markdown | `markdown.py` |
| `**texto  **` no salía en negrita: el cierre pide un carácter pegado | `markdown.py` |
| Un adjunto `..\..\Windows\System32\algo.dll` escribía fuera de la carpeta | `nombres.py` |

**Cuando toques cualquier salida o cualquier entrada de este programa,
pregúntate quién va a interpretar ese texto y con qué reglas.**

## Las decisiones que más cuesta reconstruir

### El filtro de búsqueda es "amplio y luego exacto" a propósito

DASL delimita literales con comilla simple y **no ofrece forma de escaparla**.
Es inyección SQL con otro nombre. La solución (`consulta.py`) es partir en dos:
en Outlook se filtra con un patrón amplio ya sin comillas ni comodines —puede
devolver de más, nunca de menos—, y en Python se comprueba la coincidencia
exacta. Así el trabajo pesado lo hace Outlook, que tiene índices, y la
corrección la garantiza Python.

**No "arregles" esto intentando escapar las comillas.** No se puede, y es justo
donde aparecen los agujeros.

### `markdown.py` es grande porque Word genera HTML horrible

Casi todo el módulo es limpiar el HTML antes de convertirlo. El criterio de
fondo, que ordena todo lo demás, es uno solo: **una celda de Markdown solo
admite contenido de línea.** De ahí sale que se deshaga toda tabla que lleve
dentro otra tabla, una lista o varios párrafos.

Lo que más se nota: Word escribe **cada línea como un `<p>` de margen cero**. En
Outlook se ven seguidas, pero un conversor las trata como párrafos y separa cada
una — una consulta SQL pegada en un correo salía con un hueco entre cada línea.

Y las imágenes se miden **por sus bytes, no por lo que declara la etiqueta**
(`imagenes.py` lee la cabecera de PNG, GIF y JPEG), porque el atributo miente.

### Cada propiedad COM que se lee es un viaje de ida y vuelta

Leer el asunto dos veces cuesta el doble. En el adaptador cada cosa se lee una
vez. Si añades código ahí, respétalo.

### El remitente interno de Exchange no es un correo

`SenderEmailAddress` devuelve un identificador X.500 (`/O=EXCHANGELABS/OU=...`).
La dirección real sale de otra propiedad MAPI. Sin eso, todo correo de un
compañero se ve como un galimatías.

### Una carpeta no solo tiene correos

También hay convocatorias de reunión y avisos de entrega. Pedirle el remitente a
uno de esos revienta, y un elemento ilegible no debe cortar el listado entero.

## Dependencias opcionales

`bs4`, `lxml` y `html2text` se importan **de forma perezosa** y solo hacen falta
para el comando `md`. La herramienta entera no debe depender de ellas. Si faltan,
la exportación degrada a una salida peor pero funcional, y avisa por **stderr**
(nunca por stdout: `buzon md ID > archivo.md` es un uso previsto).

## Comandos

```bash
pip install -e ".[dev]"

pytest                    # no necesita Outlook
ruff check .              # line-length 95
mypy                      # modo estricto
```

`ruff` tiene **BLE activado a propósito**: `except Exception` casi siempre
esconde un error. Los pocos sitios donde hace falta —COM lanza de todo, sin
jerarquía útil— se justifican **uno por uno** con su `# noqa: BLE001` y un
comentario al lado. No apagues la regla.

## Estilo de los docstrings

Este repo se distingue por esto, así que imítalo: los docstrings **explican el
porqué en prosa**, y a menudo la alternativa que se descartó. Un docstring que
repite la firma no aporta nada. Mira `consulta.py` o `protocolo.py` para el tono.

Los comentarios siguen la misma regla: explican por qué el código es así, no qué
hace.

## Cosas que NO debes hacer sin preguntar

* Implementar el envío de correo (rompe la invariante 1).
* Reescribir el README: es un texto muy trabajado, y su valor está en la prosa.
* Ampliar el alcance de lo que te pidieron. Si ves algo que mejorarías, dilo en
  vez de hacerlo.
* Meter datos reales en ejemplos. El repositorio es **público**: los ejemplos del
  README y de `buzon.toml.ejemplo` son ficticios a propósito, porque los
  originales llevaban nombres y correos de compañeros reales. No los "mejores"
  poniendo datos de verdad.
* Añadir dependencias al núcleo. Lo que solo sirve para un comando va como extra
  opcional con degradación.

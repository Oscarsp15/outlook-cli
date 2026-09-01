# buzon

Lee el correo de Outlook desde la terminal, y deja borradores. **No envía nada.**

```
$ buzon listar -n 5
id         fecha          de                      asunto                                          
C70C0000   hoy 03:53      Cabify                  Álvaro, tu viaje por S/64,30                 @  
C70B0000   hoy 02:56      Diego Herrera           ⏪ Resumen previo de su reunión: Comité de…      
C70A0000   30 Aug 18:41   Operador Procesos       RE: ASIGNACIÓN DE CARTERAS: AGO '26 | CORT…  @  
C7090000   30 Aug 03:00   Gustavo Palacios Vega   ASIGNACIÓN DE CARTERAS: AGO '26 | CORTE: A…  @  
C7080000   29 Aug 19:03   Litware Time, Inc.      Resumen semanal de horas                         

5 correo(s). Para leer uno: buzon ver C70C0000
```

## Por qué COM y no Microsoft Graph

Graph es la vía moderna, pero exige registrar una aplicación en Azure AD y, para
el permiso `Mail.Read` en un tenant corporativo, **el consentimiento del
administrador**. Eso puede tardar semanas o no llegar nunca.

Este programa usa COM contra el Outlook de escritorio que ya está instalado y
configurado: lee el mismo perfil que ves en pantalla, sin credenciales nuevas y
sin pedirle permiso a nadie.

El precio es que solo funciona en Windows y con **Outlook clásico** (el Outlook
nuevo de la Store no admite COM). A cambio funciona hoy.

Si algún día hace falta Graph, se añade un adaptador nuevo y no se toca nada
más: ver [Cómo está montado](#cómo-está-montado).

## Instalación

Hace falta Windows, Python 3.11 o superior y Outlook clásico configurado.

```bash
cd outlook-cli
pip install -e ".[windows]"
```

Para que `buzon md` exporte con todo —negritas, listas, enlaces, tablas e
imágenes— hace falta además el extra `md`:

```bash
pip install -e ".[windows,md]"
```

Es opcional a propósito: quien solo lista y lee correo no tiene por qué cargar
con `lxml`, que trae binarios compilados. Sin él, `md` sigue funcionando y avisa
por la salida de error de qué se está perdiendo.

Lo recomendable para una herramienta de uso diario es **pipx**, que la deja
aislada en su propio entorno pero con el comando disponible en cualquier
terminal:

```bash
pipx install -e ".[windows]"
```

Comprueba que ve tu Outlook:

```bash
buzon cuentas
```

## Uso

```bash
buzon cuentas                       # qué cuentas hay configuradas
buzon carpetas                      # el árbol de carpetas
buzon listar                        # los últimos correos
buzon listar --no-leidos            # solo los que faltan por leer
buzon listar --desde 7d             # de la última semana
buzon buscar "pase a producción"    # buscar en cualquier parte
buzon ver C70C0000                  # leer uno
buzon adjuntos C70C0000 -o ./descargas
buzon md C70C0000 -o notas/         # exportar a Markdown
buzon exportar --desde 1m > correos.jsonl

buzon redactar -p ana@contoso.com.pe -s "Pase" -b "Ya está."   # deja un borrador
buzon responder C70C0000 -b "Conforme."                        # otro borrador
```

Cualquier comando admite `--help`.

### Los identificadores cortos

El identificador de un correo en Outlook son unos 140 caracteres hexadecimales.
Copiarlo a mano no es razonable, así que la tabla enseña los **últimos ocho**, y
`ver` y `adjuntos` los aceptan —igual que los identificadores cortos de Git—:

```bash
buzon listar
buzon ver C70C     # basta con un prefijo, si no es ambiguo
```

Salen de la última búsqueda, así que si buscas otra cosa en medio, se renuevan.
El identificador largo funciona siempre.

### Fechas

`--desde` y `--hasta` entienden una fecha o una antigüedad:

| Se escribe | Significa |
|---|---|
| `2026-08-01` | ese día |
| `01/08/2026` | lo mismo |
| `2026-08-01 09:30` | ese día a esa hora |
| `7d` | los últimos 7 días |
| `2s` | las últimas 2 semanas |
| `3m` | los últimos 3 meses |

### Dónde buscar

```bash
buzon buscar "palacios" --en remitente
buzon buscar "2800"   --en cuerpo      # lento: hay que traer cada cuerpo
buzon buscar "pase"   --en asunto      # rápido
```

Sin `--en`, busca en todo. Buscar en el cuerpo obliga a traer el texto completo
de cada correo, que es la propiedad más pesada; si sabes que está en el asunto,
acótalo y va mucho más rápido.

### Exportar un correo a Markdown

```bash
buzon md C70C0000                                  # a la salida estándar
buzon md C70C0000 -o notas/                        # con nombre automático
buzon md C70C0000 -o pase.md --sin-hilo            # sin la cadena de respuestas
buzon md C70C0000 -o notas/ --con-adjuntos         # y los adjuntos al lado
buzon md C70C0000 --sin-imagenes                   # sin embeber, más ligero
```

El archivo lleva una cabecera YAML con el remitente, la fecha, los adjuntos y
**el identificador del correo**, que es lo que lo hace rastreable: dentro de un
año se puede volver al original en el buzón.

```yaml
---
asunto: "RE: ASIGNACIÓN DE CARTERAS: AGO '26 | CORTE: AGO '26"
de: "Operador Procesos"
correo_de: "operadorprocesos@contoso.com.pe"
para: ["Gustavo Palacios Vega", "Rolando Antonio Zegarra Pinto"]
copia: ["BI Financiera Contoso", "Álvaro Sotelo"]
fecha: 2026-08-30T18:41:37
carpeta: "Bandeja de entrada"
adjuntos: ["Outlook-4qz1m0vd.png", "image.png"]
id: 000000004A17E82C5B90D3418C6F2E7A1D459E0B05...
exportado: 2026-08-31T09:56:37
---
```

El cuerpo sale del **HTML** del correo, no del texto plano, y la diferencia es
grande: el texto plano trae los saltos de línea metidos cada 76 caracteres, y al
pasarlo a Markdown cada trozo queda como un párrafo suelto. Del HTML se conservan
las negritas, las listas y los enlaces. Con `--texto-plano` se fuerza el otro
camino, que aun así junta los párrafos lo mejor que puede.

**Las imágenes van dentro del archivo**, no enlazadas: las que el correo lleva
pegadas se meten como `data:` en base64 y quedan en el sitio exacto donde
estaban. Así el `.md` se puede mover de carpeta, mandar por otro lado o guardar
en un repositorio sin que se rompa nada. El precio es el tamaño —base64 ocupa un
tercio más—, así que hay `--max-imagen` (2 MB por omisión) y `--sin-imagenes`.

**El HTML se limpia antes de convertirlo**, y es lo que más se nota. Un correo
escrito en Word trae, todo a la vez:

| Lo que trae | Lo que pasaba sin limpiarlo |
|---|---|
| cientos de `&nbsp;` y caracteres de ancho cero | sangrías fantasma y líneas que parecen vacías |
| etiquetas `<o:p>` | el doble de saltos de línea que el original |
| texto en fuente **Wingdings** | una flecha `➔` se archivaba como una `à` suelta |
| la negrita partida en varios `<span>` | `Fecha límite****➔ Jueves` en medio del texto |
| la firma maquetada con una tabla | una tabla de Markdown ilegible |
| tablas con `colspan` | el visor descartaba una columna entera |
| el logo de la firma | pegado al nombre, partiendo la línea |
| **cada línea como un `<p>` de margen cero** | **una línea en blanco entre cada una** |
| una negrita que cruza un párrafo | asteriscos sueltos, visibles |
| **una tabla dentro de otra** | `---\|---` en mitad de una línea y columnas vacías |
| una lista dentro de una celda | la lista suelta y la tabla partida |

Las tablas **de datos** se respetan y se cuadran para que ningún visor pierda
columnas. Se deshacen las demás, y el criterio de fondo es uno solo: **una celda
de Markdown solo admite contenido de línea**. Así que se convierte en texto
normal toda tabla que lleve dentro otra tabla, una lista, o varios párrafos en
una celda — además de las de maquetación: una sola columna, el logo dentro, o
filas de anchos muy dispares.

El de los párrafos es el que más se nota. Word escribe **cada línea como un
`<p>` con el margen a cero**: en Outlook se ven seguidas, pero un conversor las
trata como párrafos y separa cada una. Una consulta SQL pegada en un correo
salía con un hueco entre cada línea, imposible de copiar. Un párrafo con margen
de verdad sigue separando, y uno vacío sigue dando su línea en blanco.

Y las imágenes se miden **por sus bytes, no por lo que declara la etiqueta**:
muchos correos las traen con un `max-width` y sin tamaño, y ahí no hay forma de
distinguir un logo de una captura. `imagenes.py` lee la cabecera de PNG, GIF y
JPEG, que es donde está el dato de verdad.

`--sin-hilo` corta por la primera cabecera de mensaje citado (`De:`, `From:`…).
Es una heurística y por eso hay que pedirla.

Con `--con-adjuntos` se guardan al lado, en su propia carpeta, y el Markdown los
enlaza **por el nombre que acabaron teniendo en disco**: si el correo traía
cuatro `image.png`, en disco son `image.png`, `image (2).png`… y enlazar el
nombre original dejaría tres de cada cuatro enlaces rotos.

### Dejar un borrador

El programa **no envía y no va a enviar**. Lo que hace es dejar el correo escrito
en la carpeta Borradores de Outlook, para que lo abras, lo repases y lo mandes tú.

```bash
buzon redactar -p ana@contoso.com.pe -s "Pase S.31287" -b "Ya está desplegado."
buzon redactar -p ana@contoso.com.pe -p luis@contoso.com.pe -s "Base 102" -F nota.txt
buzon redactar -p ana@contoso.com.pe -s "Cierre" -a informe.xlsx -a anexo.pdf
git log --oneline -5 | buzon redactar -p ana@contoso.com.pe -s "Lo de hoy"
```

El cuerpo sale de `--cuerpo`, de un archivo con `--archivo`, o **de la tubería**,
que es lo que convierte esto en algo encadenable: la salida de cualquier programa
se puede dejar redactada sin pasar por el portapapeles. Con `--html` el cuerpo se
pasa tal cual; sin él se escribe como texto plano, que es lo que se teclea en una
terminal.

`--para` admite las dos formas en que la gente escribe una lista, porque las dos
aparecen: `-p ana@… -p luis@…` sale de teclearlo, y `-p "ana@…, luis@…"` sale de
copiar y pegar de otro correo. Admitir solo una habría creado un destinatario
llamado `"ana@…, luis@…"` que Outlook no resuelve y que solo se descubre al abrir
el borrador.

Para responder a algo que ya está en el buzón:

```bash
buzon responder C70C0000 -b "Conforme, lo reviso mañana."
buzon responder C70C0000 --a-todos -b "Copio a todos."
buzon responder C70C0000 --reenviar -p ana@contoso.com.pe -b "Te paso esto."
```

**La cita del hilo la construye Outlook, no este programa.** `responder` usa
`Reply`, `ReplyAll` y `Forward`, que ya devuelven el cuerpo citado con su cabecera
y sus destinatarios; lo que escribes se antepone. Reconstruir la cita a mano
habría significado reinventar el formato de citado de Outlook para acabar
pareciéndosele, y equivocarse en las respuestas dentro de un hilo largo. Los tres
crean un mensaje **nuevo**: el original no se toca ni se marca como leído.

### Encadenar con otros programas

`--json` saca el resultado como JSON en vez de una tabla:

```bash
buzon listar --json | jq -r '.[] | .remitente' | sort | uniq -c | sort -rn
buzon buscar "pase" --json | jq '.[] | select(.tiene_adjuntos)'
```

Y `exportar` saca una línea de JSON por correo, sin cargar nada en memoria, para
volúmenes grandes:

```bash
buzon exportar --desde 1m > agosto.jsonl
```

Códigos de salida: `0` bien, `1` un error explicado, `2` argumentos mal escritos.

## Preferencias

Para no repetir la cuenta en cada llamada, copia `buzon.toml.ejemplo` a
`buzon.toml`:

```toml
[buzon]
cuenta = "nombre.apellido@contoso.com.pe"
limite = 25
```

Se busca en este orden: lo que indique `--config`, luego `./buzon.toml`, luego
`%LOCALAPPDATA%\buzon\buzon.toml`. Lo que pases por la línea de comandos siempre
manda sobre el archivo.

> `buzon.toml` está en el `.gitignore` a propósito: suele llevar la cuenta
> corporativa.

## No puede enviar

El programa **no puede enviar, borrar, mover ni marcar como leído**. Puede dejar
un borrador en Outlook, y nada más. No es una promesa: es una propiedad
comprobada, y está partida en dos precisamente para no diluirla.

**Lo que lee no escribe.** `adaptadores/outlook_com.py`, el módulo que trae los
correos, no llama a `Send`, `Delete`, `Save`, `Move`, `Copy` ni `Display`. Un
test lo verifica **sobre el árbol sintáctico** del módulo, así que falla si
alguien añade una de esas llamadas.

**Lo que escribe solo sabe guardar.** Crear un borrador obliga a llamar a
`Save()`, así que eso vive en un módulo aparte —`adaptadores/outlook_borradores.py`—
con su propio test de árbol sintáctico: exige que `Save` esté y **prohíbe
`Send`, `Delete`, `Move`, `Copy`, `Display`, `Close` y `SaveAs`**. Un tercer test
recorre *todos* los módulos del programa y falla si `Save` aparece en cualquier
otro, de modo que también cubre el módulo que alguien escriba mañana.

**Y el contrato lo refleja.** Son dos puertos en `protocolo.py`, no uno:
`FuenteDeCorreo` sigue sin tener ni un solo método que escriba, y
`RedactorDeBorradores` es opcional — un `Servicio` armado sin él no puede crear
borradores, y no porque se le prohíba sino porque le falta la pieza.

Además, leer un correo —incluido su cuerpo— no lo marca como leído. Está
comprobado contra un buzón real: se lee uno sin leer y sigue sin leer.

Lo único que escribe en disco son los adjuntos que le pidas y el archivo de
identificadores cortos.

> Si algún día alguien quiere que envíe, eso cambia la naturaleza del programa y
> hay que decidirlo a propósito, no de pasada: lo que hoy hace verificable el
> "no envía" es exactamente que ningún módulo llama a `Send`.

## Cómo está montado

```
cli.py            entiende los argumentos y pinta        ── no sabe de Outlook
  └ servicio.py   los casos de uso                       ── no sabe de Outlook
      └ protocolo.py   los dos contratos
          ├ FuenteDeCorreo ......... "de dónde salen los correos"
          │   ├ adaptadores/outlook_com.py         ← lee, y no sabe escribir
          │   └ adaptadores/memoria.py             ← el que usan los tests
          └ RedactorDeBorradores ... "dónde se deja un borrador"
              ├ adaptadores/outlook_borradores.py  ← el único que llama a Save
              └ adaptadores/memoria.py             ← el que usan los tests

              adaptadores/_comun.py  ← la fontanería COM que comparten los dos
```

La idea es una sola: **encerrar COM en un módulo y sacar toda la lógica de ahí.**
De eso salen tres cosas:

1. Los tests corren sin Outlook, en cualquier sistema operativo.
2. Añadir Microsoft Graph algún día es escribir un adaptador, no reescribir.
3. Lo difícil —el filtro de búsqueda, el citado de un hilo— se prueba de verdad,
   porque es lógica pura y vive fuera del adaptador (`consulta.py`, `cita.py`).

Fuera de los adaptadores solo circulan `dataclasses` congelados (`modelos.py`).
Un objeto COM nunca sale de la carpeta `adaptadores/`.

**Que sean dos puertos y no uno es la decisión que sostiene el "no envía".** Si
leer y escribir compartieran contrato, la garantía sería un comentario. Separados,
cada módulo se puede comprobar por lo que *no* contiene.

### Las trampas que resuelve el adaptador

Están explicadas en el propio archivo, pero las principales:

**El remitente interno no es un correo.** En Exchange, `SenderEmailAddress`
devuelve un identificador X.500 como `/O=EXCHANGELABS/OU=.../CN=a1b2c3`. Hay que
sacar la dirección real de otra propiedad MAPI. Sin eso, todo correo de un
compañero se ve como un galimatías.

**Una carpeta no solo tiene correos.** También hay convocatorias de reunión y
avisos de entrega; pedirle el remitente a uno de esos revienta.

**Cada propiedad que se lee es un viaje de ida y vuelta a Outlook.** Leer el
asunto dos veces cuesta el doble. Aquí cada cosa se lee una vez.

**El nombre de un adjunto lo escribió quien mandó el correo.** Uno llamado
`..\..\Windows\System32\algo.dll` escribiría fuera de la carpeta que pediste. Se
sanea, y además se comprueba que el destino final siga dentro.

### El filtro de búsqueda, y por qué es "amplio y luego exacto"

Outlook filtra con DASL, que delimita los textos con comilla simple y **no
ofrece forma de escaparla**. Un término como `O'Brien` no se puede expresar, y
uno con comillas puede cambiar el sentido de la consulta. Es el equivalente a una
inyección SQL.

La salida es partir el trabajo en dos:

1. **En Outlook** se filtra con un patrón amplio, ya sin comillas ni comodines.
   Puede devolver de más, nunca de menos.
2. **En Python** se comprueba la coincidencia exacta sobre lo que volvió.

Así el trabajo pesado lo sigue haciendo Outlook, que tiene índices, y la
corrección la garantiza Python. `tests/test_consulta.py::TestInyeccion` lo
comprueba.

## Desarrollo

```bash
pip install -e ".[dev]"
pytest                    # los tests: no necesitan Outlook
ruff check .              # estilo
mypy                      # tipos, en modo estricto
```

### Sobre la cobertura

```
cita.py                 100%   ← el citado de un hilo
consulta.py             100%   ← el filtro de búsqueda
errores.py              100%
protocolo.py            100%
markdown.py              97%
modelos.py               97%
servicio.py              95%
nombres.py               94%
presentacion.py          91%
outlook_borradores.py    88%   ← el adaptador que redacta
cli.py                   86%
outlook_com.py           81%   ← el adaptador que lee
_comun.py                72%
──────────────────────────────
TOTAL                    91%
```

Los adaptadores no llegan al 100% y no van a llegar: la parte que habla con COM
—`Dispatch`, `Restrict`, `SaveAsFile`, `Save`— solo se puede ejercitar con
Outlook delante. `_comun.py` es el que menos cubre porque es casi todo eso:
conectar con Outlook y enumerar cuentas.

Lo que sí está probado son sus **decisiones**, que es donde caben los errores:
descartar lo que no es un correo, traducir un remitente interno de Exchange,
resolver una ruta de carpeta, no cortar el listado por un elemento ilegible.
Para eso está `tests/dobles_com.py`, que imita lo justo del modelo de objetos de
Outlook —colecciones que empiezan en 1, `GetFirst`/`GetNext`, `PropertyAccessor`—
para que esas reglas se comprueben en cualquier máquina.

**Esos dobles no son un simulador de Outlook**, y conviene tenerlo claro: si
Outlook cambia de comportamiento, seguirán tan contentos. Comprueban que nuestras
reglas hacen lo que creemos, no que Outlook sea como creemos.

Por eso lo otro sigue haciendo falta: ejecutarlo contra un buzón real. Así
aparecieron cuatro fallos que ningún test de mentira habría encontrado, todos con
su prueba de regresión ahora:

| Qué pasó | Dónde |
|---|---|
| `UnicodeEncodeError` al escribir el ``●`` de "sin leer" en una consola cp1252 | `test_presentacion.py` |
| Un asunto con `[/]` rompía el detalle: `rich` lo leía como formato | `test_presentacion.py` |
| Un adjunto llamado `image (2).png` rompía el enlace de Markdown | `test_markdown.py` |
| `**texto  **` no salía en negrita: el cierre pide un carácter pegado | `test_markdown.py` |
| `SaveAsFile` fallaba al pasar de 260 caracteres de ruta | `test_nombres.py` |

Los tres del medio son el mismo error escrito tres veces: **texto que viene de
fuera y acaba interpretándose como sintaxis**, o al revés, texto que se escribió
para verse y no se interpreta. Es el mismo que el filtro DASL resuelve en la
búsqueda, y conviene tenerlo presente al tocar cualquier salida de este programa.

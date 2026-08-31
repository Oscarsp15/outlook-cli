# buzon

Lee el correo de Outlook desde la terminal. **Solo lectura.**

```
$ buzon listar -n 5
id         fecha          de                      asunto                                          
C70C0000   hoy 03:53      Cabify                  Oscar, tu viaje por S/82,45                  @  
C70B0000   hoy 02:56      Diego Herrera           ⏪ Pre-Read para su próxima reunión: Daily…      
C70A0000   30 Aug 18:41   Operador Procesos       RE: ASIGNACIÓN DE CARTERAS: AGO '26 | INTER…  @  
C7090000   30 Aug 03:00   Gustavo Palacios Vega   ASIGNACIÓN DE CARTERAS: AGO '26 | INTERFACE…  @  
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
buzon exportar --desde 1m > correos.jsonl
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
buzon buscar "diego" --en remitente
buzon buscar "2800"   --en cuerpo      # lento: hay que traer cada cuerpo
buzon buscar "pase"   --en asunto      # rápido
```

Sin `--en`, busca en todo. Buscar en el cuerpo obliga a traer el texto completo
de cada correo, que es la propiedad más pesada; si sabes que está en el asunto,
acótalo y va mucho más rápido.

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
cuenta = "alvaro.sotelo@contoso.com.pe"
limite = 25
```

Se busca en este orden: lo que indique `--config`, luego `./buzon.toml`, luego
`%LOCALAPPDATA%\buzon\buzon.toml`. Lo que pases por la línea de comandos siempre
manda sobre el archivo.

> `buzon.toml` está en el `.gitignore` a propósito: suele llevar la cuenta
> corporativa.

## Solo lectura

El programa **no puede** enviar, borrar, mover ni marcar como leído. No es una
promesa: es una propiedad comprobada.

* El contrato (`protocolo.py`) no tiene ningún método que escriba.
* El adaptador no llama a `Send`, `Delete`, `Save`, `Move`, `Copy` ni `Display`,
  y hay un test que lo verifica **sobre el árbol sintáctico** del módulo, así que
  falla si alguien añade una de esas llamadas.
* Leer un correo, incluido su cuerpo, no lo marca como leído. Está comprobado
  contra un buzón real: se lee un correo sin leer y sigue sin leer.

Lo único que escribe en disco son los adjuntos que le pidas y el archivo de
identificadores cortos.

## Cómo está montado

```
cli.py            entiende los argumentos y pinta        ── no sabe de Outlook
  └ servicio.py   los casos de uso                       ── no sabe de Outlook
      └ protocolo.py   el contrato: "de dónde salen los correos"
          ├ adaptadores/outlook_com.py   ← el único módulo que toca COM
          └ adaptadores/memoria.py       ← el que usan los tests
```

La idea es una sola: **encerrar COM en un módulo y sacar toda la lógica de ahí.**
De eso salen tres cosas:

1. Los tests corren sin Outlook, en cualquier sistema operativo.
2. Añadir Microsoft Graph algún día es escribir un adaptador, no reescribir.
3. Lo difícil —el filtro de búsqueda— se prueba de verdad, porque es lógica pura.

Fuera del adaptador solo circulan `dataclasses` congelados (`modelos.py`). Un
objeto COM nunca sale de `outlook_com.py`.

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
consulta.py     100%   ← el filtro: la lógica con riesgo
protocolo.py    100%
servicio.py      92%
config.py        93%
presentacion.py  86%
outlook_com.py   24%   ← el adaptador COM
```

Ese 24% es el número honesto y **es el resultado buscado, no un descuido**: el
código que habla con COM no se puede probar sin Outlook delante. Justamente por
eso se sacó de ahí todo lo que se pueda decidir sin Outlook, y eso sí está al
100%. Del adaptador se prueban sus funciones puras —el saneado de nombres de
adjunto— y el contrato de solo lectura.

Lo que el adaptador hace de verdad se comprueba ejecutándolo contra un buzón
real. Así aparecieron dos fallos que ningún test de mentira habría encontrado: un
`UnicodeEncodeError` al escribir el marcador de "sin leer" en una consola cp1252,
y un asunto con `[/]` que rompía el detalle porque `rich` lo leía como formato.
Los dos tienen ahora su test de regresión en `test_presentacion.py`.

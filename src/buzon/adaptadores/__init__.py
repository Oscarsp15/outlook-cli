"""Implementaciones concretas de los dos puertos de `protocolo`.

* `outlook_com` es la fuente de correo de verdad, y **no escribe nada**.
* `outlook_borradores` es el redactor, y es el único módulo del programa que
  puede llamar a `Save`. Sigue sin poder llamar a `Send`.
* `_comun` es la fontanería que los dos comparten: arrancar COM, abrir MAPI y
  encontrar la cuenta.
* `memoria` son los dos puertos en memoria, que es lo que usan los tests.

Que sean dos módulos y no uno es la forma de que "esto no manda correo" siga
siendo una propiedad comprobable y no una promesa. Ver `protocolo.py`.
"""

# Nota sobre esta versión

Esta es la versión **genérica** de este proyecto, derivada de un trabajo real
para un cliente. Cambios respecto a la versión original:

- El nombre del cliente fue reemplazado por un nombre ficticio (`Meridian`)
  en documentación (`README.md`).
- Se **excluyó** `openpages_payloads.json`: es un archivo de *salida* (no
  necesario para que la app funcione) que en la versión original contiene
  hostnames reales de la infraestructura del cliente
  (`*.actinver.com.mx`). La app genera su propio `openpages_payloads.json`
  a partir de cualquier export de Tenable que subas — no se necesita este
  archivo para correr el proyecto.

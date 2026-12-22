# Bot de Telegram · Proformas de Fletes (@FletesCabanaBot)

Proyecto paralelo a la app de esta carpeta raíz. **No modifica la app y solo lee Firebase.**

## Dónde corre
- Supabase, proyecto **ContabilidadME** → Edge Function **`fletes-bot`**.
- Tablas propias: `fletes_bot_archivos` (archivos recibidos) y `fletes_bot_sesion` (último resultado). Ver `supabase/tablas.sql`.

## Archivos
| Archivo | Contenido |
|---|---|
| `index.ts` | Comandos de Telegram, lectura de Firebase (REST), sesión en Supabase |
| `core.js` | Cálculo: **copia de la lógica de `index.html`** (agrupación, carguíos, semanas, duplicados) |
| `xlsxlite.js` | Lector/editor liviano de .xlsx (descomprime solo las hojas Base y Carguios) |
| `pdf.js` | PDF de proformas (mismo contenido que la app) |

> Si cambia una regla de cálculo en `index.html`, hay que replicarla en `core.js` y volver a desplegar la función.

## Secretos de la función (Supabase → Edge Functions → Secrets)
`FLETES_BOT_TOKEN`, `FLETES_WEBHOOK_SECRET`, `FLETES_CHAT_ID`, `FB_API_KEY`, `FB_EMAIL`, `FB_PASSWORD`, `APP_URL`.

Activar o refrescar el menú de comandos: abrir
`https://cramcbjpiwzadmoregdh.supabase.co/functions/v1/fletes-bot?setup=<FLETES_WEBHOOK_SECRET>`

## Comandos
| Comando | Qué hace |
|---|---|
| (enviar Excel) | Informe del mes (hoja *Base*) o informes de supervisores |
| `/procesar [semana]` | Resumen de la semana; carguíos por consolidar; lo ya guardado |
| `/pdf <semana o folio>` | PDF de proformas guardadas |
| `/pendientes` | Proformas sin N° de factura desde el 01-10-2026 |
| `/estado`, `/limpiar`, `/ayuda` | Sesión |

## Desplegar
Con la CLI de Supabase, copiando esta carpeta a `supabase/functions/fletes-bot/`:
`supabase functions deploy fletes-bot --no-verify-jwt --project-ref cramcbjpiwzadmoregdh`

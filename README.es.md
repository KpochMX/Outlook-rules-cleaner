# Outlook Rules Cleaner

Limpia reglas duplicadas y obsoletas de Outlook desde una tabla cómoda en el
navegador, en vez de pelearte con la ventanita de *Administrar reglas y alertas*.

*[Read this in English](README.md)*

> **Nota:** la herramienta y su interfaz están en inglés. Esta traducción cubre
> la documentación.

---

## El problema

Buzones con años de acumulación acaban con decenas de reglas repetidas: la misma
condición creada cuatro veces, reglas de gente que ya no está, versiones que
quedaron tapadas por otras. La ventana de reglas de Outlook no deja ordenar,
filtrar ni comparar, y se hace inviable pasar de veinte.

Un caso real: **108 reglas → 48**, sin perder un solo filtro.

## Lo que NO hace

No edita el archivo `.rwz`. Ese formato es binario propietario y sin documentar;
si lo modificas a mano y queda mal formado, Outlook lo rechaza entero. Este kit
trabaja contra las reglas **vivas** por COM, que es la vía que sí tiene marcha
atrás. El `.rwz` sirve solo como respaldo.

## Requisitos

- Windows
- **Outlook de escritorio (clásico)** instalado y con el perfil configurado
  Ojo: la app *nuevo Outlook* y Outlook Web **no** exponen esta interfaz.
- PowerShell 5.1 o superior (viene con Windows)
- Un navegador

No instala nada, no usa dependencias externas y no hace ninguna conexión de red.

---

## Uso

### 0. Respaldo (imprescindible)

En Outlook: `Inicio` → `Reglas` → `Administrar reglas y alertas` → `Opciones…`
→ `Exportar reglas`. Guárdalo. Es tu única marcha atrás.

### 1. Exportar

```powershell
powershell -ExecutionPolicy Bypass -File ".\1-export.ps1"
```

Solo lee. Genera `current-rules.csv` (para Excel) y `rules-editor.html`.

### 2. Revisar

Abre `rules-editor.html` con doble clic. Por cada regla eliges
**Keep** (dejar) / **Disable** (desactivar) / **Delete** (borrar), y puedes
**renombrarla** escribiendo encima de su nombre.

- **Mark exact duplicates** — deja la primera copia de cada grupo idéntico y
  marca el resto para borrar
- **Duplicates only** — oculta las reglas únicas
- La columna **Dup** colorea los grupos; `·1st` señala la copia que sobrevive
- Buscador por nombre, remitente o carpeta
- **Renombrar**: el nombre de la regla es un campo editable. Escribe otro y la
  fila se tiñe de azul, con el nombre anterior tachado debajo. Es independiente
  de la acción, así que puedes renombrar *y* conservar, o renombrar *y*
  desactivar. Si eliges **Delete** el campo se bloquea: renombrar algo que vas a
  borrar no tiene sentido. Los nombres en blanco o sin cambios se ignoran.

Pulsa **Download cleanup plan**. Mueve el `.json` junto a los scripts, o déjalo
en Descargas — el paso 3 mira en ambos sitios, empezando por la del script.

### 3. Aplicar

```powershell
powershell -ExecutionPolicy Bypass -File ".\2-apply.ps1"
```

Eso es un **simulacro**: enseña qué haría, línea por línea, sin tocar nada.
Cuando el resultado te convenza:

```powershell
powershell -ExecutionPolicy Bypass -File ".\2-apply.ps1" -Apply
```

### 4. Repetir

Vuelve al paso 1 para refrescar. **Es obligatorio si vas a hacer otra ronda:**
la pestaña que tengas abierta sigue con la lista vieja en memoria, y el plan
saldría mezclando reglas que ya no existen.

#### Reutilizar el editor

No hay nada que limpiar a mano:

- `rules-editor.html` y `current-rules.csv` se **sobrescriben** en cada
  ejecución de `1-export.ps1`.
- **Recarga la pestaña del navegador** (<kbd>Ctrl</kbd>+<kbd>F5</kbd>) o vuelve a
  abrir el archivo. El archivo en disco ha cambiado, pero una pestaña abierta
  sigue sirviendo la copia vieja: es la forma más fácil de acabar con un plan
  lleno de reglas que ya borraste.
- **Borra los planes viejos en cuanto los apliques.** El navegador nunca
  sobrescribe una descarga: un segundo `cleanup-plan.json` se guarda como
  `cleanup-plan(1).json`. `2-apply.ps1` coge el más reciente y te lista todos los
  que encuentra, y avisa si el plan es más antiguo que tu última exportación.

#### Dónde busca el plan

`2-apply.ps1` busca `cleanup-plan*.json` en dos sitios y se queda con el más
reciente, mostrando la lista completa si hay más de uno:

1. **La carpeta donde están los scripts** — para que la herramienta sea portable:
   copia la carpeta a un USB o a otro equipo, deja el plan dentro y funciona.
2. **Tu carpeta de Descargas**, resuelta en cada equipo desde el known folder de
   Windows (nunca una ruta codificada), porque es donde descarga el navegador.

`-Plan <ruta>` tiene prioridad sobre ambos.

---

## Probarlo sin Outlook

```powershell
powershell -ExecutionPolicy Bypass -File ".\demo\generate-demo.ps1"
```

Genera `demo/demo-editor.html` con 17 reglas inventadas y 4 grupos duplicados.

---

## Salvaguardas

El borrado de reglas no tiene deshacer, así que el script asume lo peor:

| Salvaguarda | Qué hace |
|---|---|
| **Simulacro por defecto** | Sin `-Apply` nunca escribe |
| **Nunca la última copia** | Si marcas todas las copias de una regla, omite el grupo y avisa. Para eliminarla del todo hay que pasar `-DeleteWholeGroup` |
| **Revalida antes de borrar** | Relee el nombre en ese índice justo antes; si no coincide, aborta esa regla |
| **Orden descendente** | Borra de índice mayor a menor, para que al eliminar uno no se desplacen los objetivos siguientes |

### Cómo empareja las reglas

No usa la posición: los índices se mueven al borrar y Outlook los reordena al
sincronizar con Exchange. Usa una **huella**:

```
huella = Nombre || Condiciones || Acciones
```

Si el plan marca `k` copias de una huella y en Outlook existen `n`:

- `k < n` → borra `k`, sobreviven `n-k`
- `k = n` → **bloqueado** (salvo `-DeleteWholeGroup`)
- `k > n` → omite el grupo y avisa (tu exportación está desactualizada)

Como las copias duplicadas son idénticas, da igual *cuál* se borre: solo importa
cuántas. Por eso el emparejamiento sobrevive a que cambien de sitio.

### Renombrar

Los renombrados se aplican **antes** que los borrados, porque renombrar no mueve
los índices y borrar sí. El simulacro muestra cada uno como
`'nombre viejo' -> 'nombre nuevo'`.

A diferencia de borrar, renombrar es trivialmente reversible: vuelves a ejecutar
la herramienta y lo renombras de vuelta. Solo cambia la etiqueta — condiciones,
acciones y orden de ejecución quedan intactos, así que tu filtrado no varía.

Dos detalles a tener en cuenta:

- Outlook **permite nombres repetidos**, así que nada te impide renombrar dos
  reglas igual. La herramienta empareja por la huella completa, no solo por el
  nombre, así que sigue funcionando — pero pierdes poder distinguirlas de un
  vistazo.
- Renombrar cambia la huella. Cualquier plan generado antes del renombrado queda
  obsoleto; vuelve a exportar antes de la siguiente ronda (que es lo que debes
  hacer de todos modos).

### Eliminar una regla por completo

Una vez limpiados los duplicados, cada regla existe una sola vez. Marcar esa
única copia ya no es "quitar un duplicado", es "eliminar la regla" — así que la
ejecución se detiene y te avisa:

```
! 'Weekly newsletter': this would delete all 1 copies, leaving none. SKIPPED.
  (to remove the rule entirely use -DeleteWholeGroup)
```

No se aplicó nada. Vuelve a ejecutarlo con el flag cuando sea justo lo que
quieres:

```powershell
powershell -ExecutionPolicy Bypass -File ".\2-apply.ps1" -Apply -DeleteWholeGroup
```

**El flag afecta a todo el plan, no a una regla concreta.** Si un mismo plan
mezcla las dos intenciones, pártelo en dos pasadas para que la red de seguridad
siga cubriendo los duplicados. Supongamos que el editor muestra esto:

| Regla | Copias vivas | Lo que quieres |
|---|---|---|
| `Weekly newsletter` | 4 | dejar 1, quitar los 3 duplicados |
| `Delivery alerts` | 1 | eliminarla, la mensajería cambió |

Hacerlo de una sola vez con `-DeleteWholeGroup` funcionaría, pero también
desarma la protección de `Weekly newsletter`: si te equivocas y marcas las 4, la
regla desaparece sin decir nada. Mejor en dos pasadas:

1. Marca solo las 3 copias sobrantes de `Weekly newsletter` → ejecuta **sin** el flag
2. Vuelve a exportar, marca `Delivery alerts` → ejecuta **con** `-DeleteWholeGroup`

Antes de eliminar una regla del todo, comprueba que ningún otro filtro cubra sus
remitentes o asuntos. La herramienta no lo deduce por ti: borrará sin más la
única regla que filtraba una dirección, y ese correo pasará a quedarse en la
Bandeja de entrada.

---

## Limitaciones

- **Borra, desactiva y renombra.** No crea reglas ni edita sus condiciones y
  acciones. Si dos reglas se solapan parcialmente y quieres fusionarlas, hay que
  hacerlo a mano en Outlook.
- **"Duplicado" significa idéntico** en nombre, condiciones y acciones. Reglas
  parecidas pero no iguales no se marcan solas: para eso está la tabla.
- No detecta reglas obsoletas por sí solo. Que una regla apunte a alguien que ya
  no trabaja contigo no es algo que el script pueda saber.
- Lee las condiciones habituales (remitente, asunto, cuerpo, destinatario,
  cuenta, adjuntos…). Una regla con condiciones muy exóticas se exportará con la
  huella incompleta; en ese caso el emparejamiento avisa en vez de adivinar.

---

## Notas técnicas

Cosas que costaron encontrar, por si tocas el código:

- **No obtengas la colección COM a través del pipeline.** Envolver
  `$Store.GetRules()` en una función hace que PowerShell la desenrolle en un
  array, y entonces `.Item(n)` pasa a ser el indexador del array (base 0) en vez
  del de COM (base 1). Todo se desplaza una posición y el último índice lanza
  *"Index was outside the bounds of the array"*. Hay que asignar directo.
- **Las direcciones de destinatarios llegan a veces vacías**, lo que partía un
  mismo grupo de duplicados en varios. `Join-Norm` limpia, ordena y deduplica
  antes de formar la huella.
- **`ExecutionOrder` no es único**: puede haber reglas distintas que compartan el
  mismo valor. No sirve como identificador.
- **La colección COM falla de forma intermitente** tras muchas lecturas seguidas;
  `Read-Rules` reintenta re-adquiriéndola.
- **`overflow-x:auto` rompe un `thead` sticky**: convierte el contenedor en scroll
  container, así que la cabecera se pega a *él* y no a la ventana, y acaba
  flotando sobre las filas. La tabla usa `table-layout:fixed` con anchos por
  columna.
- **No asignes `tr.className` entero** al pintar una fila: borra la clase del
  filtro y las filas ocultas reaparecen.

## Archivos

| Archivo | Qué es |
|---|---|
| `1-export.ps1` | Lee las reglas y genera CSV + editor. Solo lectura. |
| `2-apply.ps1` | Aplica el plan (borrar / desactivar / renombrar). Simulacro por defecto. |
| `_common.ps1` | Lógica compartida (huella, lectura COM). No se ejecuta suelto. |
| `template.html` | Plantilla del editor. No borrar. |
| `demo/generate-demo.ps1` | Editor de ejemplo con datos inventados. |

## Licencia

MIT. Ver [LICENSE](LICENSE).

## Aviso

Esta herramienta modifica la configuración de tu Outlook. Haz el respaldo del
paso 0 y usa siempre el simulacro antes de aplicar. Se entrega sin garantía.

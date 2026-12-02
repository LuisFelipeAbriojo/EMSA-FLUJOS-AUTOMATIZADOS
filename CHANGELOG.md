# Cambios

## 0.3.1 (sin publicar)
### Corregido
- Lo que está debajo de la línea roja de cada hoja del libro bancos (provisionados: planillas, AFP, compras previstas,
  cuotas futuras) ya no entra al clasificado ni al flujo, aunque tenga fecha del mes. Los que tienen fecha del mes se
  listan en los avisos del libro bancos.
- Los movimientos reales del día 1 del mes siguiente ya no se pasan al mes que se cierra por tener un provisionado del
  mes debajo de la línea.
- Un título de sección con un espacio en blanco en CONCEPTO ya no se confunde con un movimiento: antes la sección
  entera se pegaba a la de arriba (ESSA BCP-009, PAGO PROVEEDORES).
- Un subtotal como `=SUM(D40)` que suma solo la primera fila de su sección crece con la sección.
- La sección INTERESES OVERNIGHT con el vínculo en la misma fila del título (SBSA: `C22 = +F19`) ya no pierde su
  título, y el interés overnight vuelve a registrarse en el abono.
- En una hoja sin sección INTERESES OVERNIGHT, el interés overnight va a OTROS INGRESOS y el abono queda como capital
  (REVO SANT$). Antes el abono entraba completo y el interés no se separaba.
- El control "todas las líneas de la hoja mensual llegan a TOTAL" acepta las que llegan por una celda puente
  (RENE: TOTAL toma `SET!F23 = E23-E51`, las transferencias entre cuentas ya netas).
- Una sección con movimientos que ninguna cuenta vincula (ej. PAGO CTS fuera de mayo y noviembre) se vincula a la
  línea de la hoja mensual que tiene su mismo nombre.
- El saldo inicial del mes nuevo en TOTAL siempre sigue al saldo final del mes anterior, aunque la columna ya trajera otra fórmula.
- Las fórmulas que apuntan a otro libro quedan con su valor guardado, en vez de salir como `#REF!`.

### Agregado
- Las transferencias al exterior en dólares de **BCP (24)** e **IBK (20)** traen la comisión adentro: el armado deja
  la transferencia neta y pasa la comisión a GASTOS BANCARIOS como "COM TRANSF EXTERIOR". BIF la cobra en otra fila y
  no se resta. Los montos viven en `config.toml`.
- Si el libro bancos ya trae la categoría de cada movimiento (columna COD_FCAJA, como ELSA), esa manda sobre el modelo.
  Lo que el modelo había propuesto queda como alternativa.
- Las hojas por cuenta del Excel clasificado traen una columna CATEGORIA con lista desplegable y una columna EXCLUIR.
  Se puede corregir ahí o en MOVIMIENTOS; si se cambió en los dos lados, manda la hoja de la cuenta.
- **EXCLUIR:** un movimiento con SI no entra al flujo. Queda tachado y al final de su hoja, y el armado lo lista en las
  notas y descuenta su efecto del saldo del libro en el control de saldo final.
- Armar flujo toma las correcciones de las hojas por cuenta sin necesidad de regenerar.
- Empresa **RENE**: su libro bancos ya se clasifica. Como aún no tiene flujos en el histórico, el modelo puede
  proponerle cualquier categoría que usen las demás empresas, hasta que su primer flujo entre al histórico.
- Regla **PAGO CTS**: los egresos que dicen CTS van a esa sección aunque el modelo no la conozca, porque el histórico
  no tiene meses de pago de CTS. Las transferencias, comisiones, retenciones judiciales y EAR quedan fuera de la regla.
  Las reglas viven en `config.toml`, y lo que el modelo había propuesto queda como alternativa.
- Control de líneas de la hoja mensual que no llegan a TOTAL.
- Aviso de diferencia entre el saldo final de TOTAL y el de la hoja mensual.

### Cambiado
- "Actualizar hojas por cuenta" pasa a llamarse **Regenerar** y toma también las correcciones hechas en cada hoja.
- Al subir archivos, cada selección se suma a las anteriores, así se pueden elegir desde distintas carpetas. La lista permite quitar uno o todos.

## 0.3.0
### Agregado
- Paso **Actualizar histórico**: recibe un `.zip` con flujos corregidos y el `historico.csv` vigente, y entrega el histórico con fecha, un reporte y el modelo reentrenado.
- Reemplazo por empresa y periodo, sin tocar lo demás.
- Rechazo de Excel clasificados, notas, proyectados, archivos dañados, duplicados, flujos con fechas de otro mes y flujos armados que nadie volvió a guardar.
- Comandos `armar`, `historico` y `rehacer` en la línea de comandos.
- Progreso visible en los pasos largos.
- `docs/` con la arquitectura y el inventario de ajustes mensuales.

### Cambiado
- La interfaz queda en cuatro pasos: Modelo, Clasificar, Armar flujo y Actualizar histórico.
- "Enseñarle al modelo" ya no existe: el histórico solo aprende de flujos entregados. Rehacer las hojas por cuenta queda como opción del paso 2.
- Las filas de flujos cerrados con la fecha escrita como texto ahora entran al histórico.

### Quitado
- `index.html` de la raíz y `LEEME.md`: la app se construye y publica sola.

## 0.2.0
### Agregado
- Paso **Armar flujo**: del Excel clasificado y el flujo anterior sale el RESUMEN FLUJO del mes, con validaciones y notas para la Jefa de Finanzas.
- Evaluador de fórmulas propio, para validar y guardar valores calculados sin Excel.
- Llenado de hojas Over y FM, y cálculo de intereses overnight como abono menos cargo.
- Lectura del formato de libro de ELSA.

### Cambiado
- El proyecto pasa a ser un paquete `src/flujos` con configuración TOML, logging, ruff y pytest.
- La interfaz se separa en HTML, CSS y JS.
- GitHub Actions valida privacidad, estilo y pruebas, y publica la app.

### Seguridad
- Candado de privacidad: `.gitignore` estricto, hook de pre-commit y correo noreply en los commits.

## 0.1.0
- Clasificador en el navegador con Pyodide, publicado en GitHub Pages.
- ITF de la misma fila separado a su categoría.
- Transferencias ordenadas por tipo de operación y fecha.
- Fechas mal digitadas contadas según su ubicación en el libro.

# Auditoría / Conciliación de órdenes

Script de Node.js para conciliar órdenes de Binance con transacciones bancarias a partir de dos archivos Excel, normalizando montos y generando un archivo final con tres hojas:

- `Crypto Orders`
- `Bank Transactions`
- `Reconciliation`

## Versión

- Versión del proyecto: `1.0.0`
- Dependencia principal: `exceljs` `4.4.0`
- Dependencia instalada en el proyecto: `csv-parser` `3.2.1`

## Requisitos

- Node.js instalado
- Dependencias del proyecto instaladas con `pnpm install`

## Archivos necesarios

Coloca estos archivos en la raíz del proyecto, junto a `auditory.js`:

- `bin_orders.xlsx`
- `transacion_banco.xlsx`

Archivo de salida generado por el script:

- `Conciliacion_Final.xlsx`

Nota: el archivo `bin_orders.csv` está en el workspace, pero este script no lo usa en su implementación actual.

## Uso

1. Instala las dependencias:

   ```bash
   pnpm install
   ```

2. Asegúrate de que los archivos de entrada estén en la raíz del proyecto:

   - `bin_orders.xlsx`
   - `transacion_banco.xlsx`

3. Ejecuta el script:

   ```bash
   node auditory.js
   ```

4. Revisa el archivo generado:

   - `Conciliacion_Final.xlsx`

## Qué hace el script

El script:

1. Lee la hoja principal de cada archivo Excel.
2. Busca los encabezados esperados en cada fuente.
3. Normaliza montos para comparar valores con hasta 2 decimales truncados.
4. Agrupa coincidencias entre Binance y banco.
5. Genera un Excel final con el detalle de ambas fuentes y una hoja de conciliación.

## Encabezados esperados

### Archivo Binance

El archivo `bin_orders.xlsx` debe incluir encabezados como:

- `Número de orden`
- `Tipo de orden`
- `Precio total`
- `Cantidad`
- `Estado`
- `Hora de creación`

### Archivo Banco

El archivo `transacion_banco.xlsx` debe incluir encabezados como:

- `Referencia`
- `Descripción`
- `Monto Bs.`

Además, el script toma como coincidencia bancaria la fila cuya descripción sea:

- `PAGO A TERCEROS VIA INTERNET`

## Salida

El archivo `Conciliacion_Final.xlsx` se genera en la misma carpeta del script e incluye:

- Hoja de órdenes cripto
- Hoja de transacciones bancarias
- Hoja de conciliación final

## Problemas comunes

- Si el script no encuentra datos, verifica que los nombres de los encabezados coincidan exactamente con los esperados.
- Si no se genera salida, confirma que ambos archivos de entrada existan en la raíz del proyecto y que tengan extensión `.xlsx`.
- Si los montos no concilian, revisa que el formato numérico de las celdas sea consistente y que la descripción bancaria coincida exactamente.

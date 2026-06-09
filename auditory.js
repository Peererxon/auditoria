const ExcelJS = require("exceljs");

// Rutas de tus archivos .xlsx reales
const FILE1_PATH = "./bin_orders.xlsx"; // Archivo que adjuntaste
const FILE2_PATH = "./transacion_banco.xlsx"; // Tu segundo archivo (Transacciones Bancarias)
const OUTPUT_EXCEL_PATH = "./Processed_Financial_Data.xlsx";

/**
 * Encuentra dinámicamente en qué fila y columnas están los encabezados requeridos.
 * Esto evita el error "A Cell needs a Row" si el archivo tiene títulos arriba.
 */
function findHeadersAndStartRow(sheet, requiredHeaderName) {
	let headerRowNumber = 1;
	const headerMapping = {};

	sheet.eachRow((row, rowNumber) => {
		row.eachCell({ includeEmpty: false }, (cell) => {
			if (cell.value && cell.value.toString().trim() === requiredHeaderName) {
				headerRowNumber = rowNumber;
			}
		});
	});

	// Una vez encontrada la fila real, mapeamos todas sus columnas
	sheet
		.getRow(headerRowNumber)
		.eachCell({ includeEmpty: false }, (cell, colNumber) => {
			if (cell.value) {
				headerMapping[cell.value.toString().trim()] = colNumber;
			}
		});

	return { headerRowNumber, headerMapping };
}

async function processExcelFinancialData() {
	try {
		console.log("Leyendo y analizando archivos Excel...");

		// 1. Cargar Archivo 1
		const workbook1 = new ExcelJS.Workbook();
		await workbook1.xlsx.readFile(FILE1_PATH);
		const sheet1Input = workbook1.worksheets[0];

		// 2. Cargar Archivo 2
		const workbook2 = new ExcelJS.Workbook();
		await workbook2.xlsx.readFile(FILE2_PATH);
		const sheet2Input = workbook2.worksheets[0];

		// --- CONFIGURACIÓN DEL EXCEL DE SALIDA ---
		const outputWorkbook = new ExcelJS.Workbook();

		const sheet1 = outputWorkbook.addWorksheet("Crypto Orders");
		sheet1.columns = [
			{ header: "Número de orden", key: "orderId", width: 25 },
			{ header: "Tipo de orden", key: "orderType", width: 15 },
			{ header: "Precio total", key: "totalPrice", width: 15 },
			{ header: "Cantidad", key: "amount", width: 15 },
			{ header: "Estado", key: "status", width: 15 },
			{ header: "Hora de creación", key: "createdAt", width: 20 },
		];

		const sheet2 = outputWorkbook.addWorksheet("Bank Transactions");
		sheet2.columns = [
			{ header: "Referencia", key: "reference", width: 20 },
			{ header: "Descripción", key: "description", width: 35 },
			{ header: "Monto Bs.", key: "amountBs", width: 15 },
		];

		const sheet3 = outputWorkbook.addWorksheet("Filtered Arrays Summary");
		sheet3.columns = [
			{ header: "Origen", key: "source", width: 25 },
			{ header: "ID", key: "id", width: 25 },
			{ header: "Valor (Convertido)", key: "value", width: 20 },
		];

		// --- PROCESAMIENTO SEGURO DEL ARCHIVO 1 (Órdenes Crypto) ---
		const buyOrdersArray = [];

		// Buscamos dónde empieza la tabla buscando un encabezado clave: "Número de orden"
		const info1 = findHeadersAndStartRow(sheet1Input, "Número de orden");
		console.log(`Tabla 1 detectada en la fila: ${info1.headerRowNumber}`);

		sheet1Input.eachRow((row, rowNumber) => {
			// Ignoramos todo lo que esté antes o en la fila de encabezados
			if (rowNumber <= info1.headerRowNumber) return;

			// Control de error preventivo: verificar que la celda exista antes de pedir su valor
			const getCellValue = (headerName) => {
				const colIdx = info1.headerMapping[headerName];
				return colIdx ? row.getCell(colIdx).value : null;
			};

			const orderId = getCellValue("Número de orden")?.toString();
			const orderType = getCellValue("Tipo de orden")?.toString();
			const totalPriceRaw = getCellValue("Precio total");
			const amount = getCellValue("Cantidad");
			const status = getCellValue("Estado");
			const createdAt = getCellValue("Hora de creación");

			if (orderId) {
				sheet1.addRow({
					orderId,
					orderType,
					totalPrice: totalPriceRaw,
					amount,
					status,
					createdAt,
				});

				// Filtrado en Node
				if (orderType && orderType.trim() === "Buy") {
					const value =
						typeof totalPriceRaw === "number"
							? totalPriceRaw
							: parseFloat(totalPriceRaw);
					if (!isNaN(value)) {
						buyOrdersArray.push({ id: orderId, value: value });
					}
				}
			}
		});

		// --- PROCESAMIENTO SEGURO DEL ARCHIVO 2 (Banco) ---
		const bankTransArray = [];

		// Buscamos dónde empieza la tabla buscando un encabezado clave: "Referencia"
		const info2 = findHeadersAndStartRow(sheet2Input, "Referencia");
		console.log(`Tabla 2 detectada en la fila: ${info2.headerRowNumber}`);

		sheet2Input.eachRow((row, rowNumber) => {
			if (rowNumber <= info2.headerRowNumber) return;

			const getCellValue = (headerName) => {
				const colIdx = info2.headerMapping[headerName];
				return colIdx ? row.getCell(colIdx).value : null;
			};

			const reference = getCellValue("Referencia")?.toString();
			const description = getCellValue("Descripción")?.toString();
			const amountBsRaw = getCellValue("Monto Bs.");

			if (reference) {
				sheet2.addRow({ reference, description, amountBs: amountBsRaw });

				// Filtrado en Node
				if (
					description &&
					description.trim() === "PAGO A TERCEROS VIA INTERNET"
				) {
					const numericValue =
						typeof amountBsRaw === "number"
							? amountBsRaw
							: parseFloat(amountBsRaw);
					if (!isNaN(numericValue)) {
						const value = Math.abs(numericValue);
						bankTransArray.push({ id: reference, value: value });
					}
				}
			}
		});

		// --- ORDENAMIENTO DE ARRAYS (LADO NODE) ---
		buyOrdersArray.sort((a, b) => a.value - b.value);
		bankTransArray.sort((a, b) => a.value - b.value);

		// Volcar resultados en la Hoja 3
		buyOrdersArray.forEach((item) =>
			sheet3.addRow({
				source: "Archivo 1 (Buy Orders)",
				id: item.id,
				value: item.value,
			}),
		);
		bankTransArray.forEach((item) =>
			sheet3.addRow({
				source: "Archivo 2 (Pagos a Terceros)",
				id: item.id,
				value: item.value,
			}),
		);

		// Estilos finales
		[sheet1, sheet2, sheet3].forEach((sheet) => {
			sheet.getRow(1).font = { bold: true };
			sheet.getRow(1).alignment = { vertical: "middle", horizontal: "center" };
		});

		await outputWorkbook.xlsx.writeFile(OUTPUT_EXCEL_PATH);
		console.log(
			`\n¡Éxito! Archivo generado correctamente en: ${OUTPUT_EXCEL_PATH}`,
		);
	} catch (error) {
		console.error("Error procesando archivos Excel:", error);
	}
}

processExcelFinancialData();

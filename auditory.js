const ExcelJS = require("exceljs");

const FILE1_PATH = "./bin_orders.xlsx";
const FILE2_PATH = "./transacion_banco.xlsx";
const OUTPUT_EXCEL_PATH = "./Conciliacion_Final.xlsx";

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

	sheet
		.getRow(headerRowNumber)
		.eachCell({ includeEmpty: false }, (cell, colNumber) => {
			if (cell.value) {
				headerMapping[cell.value.toString().trim()] = colNumber;
			}
		});

	return { headerRowNumber, headerMapping };
}

/**
 * NUEVO: Función para estandarizar los montos.
 * Trunca estrictamente a 2 decimales para que 7263.553 (Binance)
 * haga match perfecto con 7263.55 (Banco).
 * tratalo como string, truncalo a 2 decimales sin redondear, y luego conviértelo a número.
 * Si el valor no es un número válido, devuelve null para que se ignore en la conciliación.
 */
function normalizarMonto(valorRaw) {
	if (typeof valorRaw === "number") {
		valorRaw = valorRaw.toString();
	} else if (typeof valorRaw !== "string") {
		return null; // No es un formato válido
	}

	const match = valorRaw.match(/-?\d+(\.\d+)?/);
	if (!match) return parseFloat(valorRaw);

	const numStr = match[0];
	const [integerPart, decimalPart = ""] = numStr.split(".");
	const truncatedDecimal = decimalPart.slice(0, 2); // Trunca a 2 decimales sin redondear
	const normalizedStr = `${integerPart}.${truncatedDecimal}`;
	return parseFloat(normalizedStr);
}

async function ejecutarConciliacion() {
	try {
		console.log("Cargando archivos Excel...");
		const workbook1 = new ExcelJS.Workbook();
		await workbook1.xlsx.readFile(FILE1_PATH);
		const sheet1Input = workbook1.worksheets[0];

		const workbook2 = new ExcelJS.Workbook();
		await workbook2.xlsx.readFile(FILE2_PATH);
		const sheet2Input = workbook2.worksheets[0];

		// --- 1. EXTRACTORES DE DATOS ---
		const binanceRows = [];
		const info1 = findHeadersAndStartRow(sheet1Input, "Número de orden");

		sheet1Input.eachRow((row, rowNumber) => {
			if (rowNumber <= info1.headerRowNumber) return;
			const getVal = (name) => {
				const idx = info1.headerMapping[name];
				return idx ? row.getCell(idx).value : null;
			};

			const orderId = getVal("Número de orden")?.toString()?.trim();
			const orderType = getVal("Tipo de orden")?.toString()?.trim();
			const totalPriceRaw = getVal("Precio total");
			const amount = getVal("Cantidad");
			const status = getVal("Estado")?.toString()?.trim();
			const createdAt = getVal("Hora de creación")?.toString()?.trim();

			if (orderId) {
				let parsedValue = null;
				if (orderType === "Buy") {
					if (totalPriceRaw == "73656.018") {
						console.log(
							"Valor original detectado en Binance:",
							totalPriceRaw,
							"Orden ID:",
							orderId,
						);
					}
					// Normalizamos el monto de Binance (ej. 7263.553 -> 7263.55)
					parsedValue = normalizarMonto(totalPriceRaw);
				}
				binanceRows.push({
					orderId,
					orderType,
					totalPrice: totalPriceRaw,
					amount,
					status,
					createdAt,
					parsedValue: parsedValue,
				});
			}
		});

		const bankRows = [];
		const info2 = findHeadersAndStartRow(sheet2Input, "Referencia");

		sheet2Input.eachRow((row, rowNumber) => {
			if (rowNumber <= info2.headerRowNumber) return;
			const getVal = (name) => {
				const idx = info2.headerMapping[name];
				return idx ? row.getCell(idx).value : null;
			};

			const reference = getVal("Referencia")?.toString()?.trim();
			const description = getVal("Descripción")?.toString()?.trim();
			const amountBsRaw = getVal("Monto Bs.");
			if (amountBsRaw == "-73656.01") {
				console.log(
					"Valor original detectado en Banco:",
					amountBsRaw,
					"Descripción:",
					description,
				);
			}
			if (reference) {
				let parsedValue = null;
				if (description === "PAGO A TERCEROS VIA INTERNET") {
					// Normalizamos el monto del Banco y extraemos el absoluto
					const normalRaw = normalizarMonto(amountBsRaw);
					if (normalRaw !== null) parsedValue = Math.abs(normalRaw);
				}
				bankRows.push({
					reference,
					description,
					amountBs: amountBsRaw,
					parsedValue: parsedValue,
				});
			}
		});

		// --- 2. AGRUPAMIENTO DE MONTOS YA NORMALIZADOS ---
		const binanceGroups = {};
		binanceRows.forEach((r) => {
			if (r.parsedValue !== null) {
				if (!binanceGroups[r.parsedValue]) binanceGroups[r.parsedValue] = [];
				binanceGroups[r.parsedValue].push(r);
			}
		});

		const bankGroups = {};
		bankRows.forEach((r) => {
			if (r.parsedValue !== null) {
				if (!bankGroups[r.parsedValue]) bankGroups[r.parsedValue] = [];
				bankGroups[r.parsedValue].push(r);
			}
		});
		// --- 3. ALGORITMO DE CONCILIACIÓN UNO A UNO ---
		const allUniqueValues = new Set([
			...Object.keys(binanceGroups).map(Number),
			...Object.keys(bankGroups).map(Number),
		]);
		const binanceSet = new Set(Object.keys(binanceGroups));

		const bankOnlyGroups = Object.keys(bankGroups).filter(
			(key) => !binanceSet.has(key),
		);

		console.log("Grupos que están en bank y no en binance:", bankOnlyGroups);
		const sheet3Data = [];
		const yellowBankValues = new Set();
		const yellowBinanceValues = new Set();

		allUniqueValues.forEach((value) => {
			const bList = binanceGroups[value] || [];
			const kList = bankGroups[value] || [];
			const maxLen = Math.max(bList.length, kList.length);

			for (let i = 0; i < maxLen; i++) {
				const bItem = bList[i];
				const kItem = kList[i];

				if (bItem && kItem) {
					// MATCH EXITOSO
					sheet3Data.push({
						opBinance: bItem.orderId,
						usdt: bItem.amount,
						hora: bItem.createdAt,
						ves: kItem.parsedValue, // Usar el valor normalizado para consistencia visual
						opBanco: kItem.reference,
						orphans: "",
					});
				} else if (kItem) {
					// HUÉRFANO BANCARIO
					sheet3Data.push({
						opBinance: "",
						usdt: "",
						hora: "",
						ves: kItem.parsedValue,
						opBanco: kItem.reference,
						orphans: kItem.reference,
					});

					yellowBankValues.add(value);
					if (bList.length > 0) yellowBinanceValues.add(value);
				} else if (bItem) {
					// HUÉRFANO BINANCE
					sheet3Data.push({
						opBinance: bItem.orderId,
						usdt: bItem.amount,
						hora: bItem.createdAt,
						ves: "",
						opBanco: "",
						orphans: "",
					});
				}
			}
		});

		// --- 4. EXPORTACIÓN CON COLORES Y FORMATO ---
		const outputWorkbook = new ExcelJS.Workbook();
		const yellowFill = {
			type: "pattern",
			pattern: "solid",
			fgColor: { argb: "FFFFE066" },
		};

		// Hoja 1: Binance
		const sheet1 = outputWorkbook.addWorksheet("Crypto Orders");
		sheet1.columns = [
			{ header: "Número de orden", key: "orderId", width: 25 },
			{ header: "Tipo de orden", key: "orderType", width: 15 },
			{ header: "Precio total", key: "totalPrice", width: 15 },
			{ header: "Cantidad", key: "amount", width: 15 },
			{ header: "Estado", key: "status", width: 15 },
			{ header: "Hora de creación", key: "createdAt", width: 20 },
		];
		binanceRows.forEach((row) => {
			const addedRow = sheet1.addRow(row);
			if (
				row.parsedValue !== null &&
				yellowBinanceValues.has(row.parsedValue)
			) {
				addedRow.eachCell((cell) => (cell.fill = yellowFill));
			}
		});

		// Hoja 2: Banco
		const sheet2 = outputWorkbook.addWorksheet("Bank Transactions");
		sheet2.columns = [
			{ header: "Referencia", key: "reference", width: 20 },
			{ header: "Descripción", key: "description", width: 35 },
			{ header: "Monto Bs.", key: "amountBs", width: 15 },
		];
		bankRows.forEach((row) => {
			const addedRow = sheet2.addRow(row);
			if (row.parsedValue !== null && yellowBankValues.has(row.parsedValue)) {
				addedRow.eachCell((cell) => (cell.fill = yellowFill));
			}
		});

		// Hoja 3: Conciliación
		const sheet3 = outputWorkbook.addWorksheet("Reconciliation");
		sheet3.columns = [
			{ header: "#op binance", key: "opBinance", width: 25 },
			{ header: "usdt", key: "usdt", width: 15 },
			{ header: "hora", key: "hora", width: 20 },
			{ header: "VES", key: "ves", width: 15 },
			{ header: "#op banco", key: "opBanco", width: 20 },
			{ header: "orphans", key: "orphans", width: 20 },
		];
		sheet3Data.forEach((data) => sheet3.addRow(data));

		[sheet1, sheet2, sheet3].forEach((sheet) => {
			sheet.getRow(1).font = { bold: true };
			sheet.getRow(1).alignment = { vertical: "middle", horizontal: "center" };
		});

		await outputWorkbook.xlsx.writeFile(OUTPUT_EXCEL_PATH);
		console.log(
			`\n¡Corrección aplicada! Archivo limpio generado en: ${OUTPUT_EXCEL_PATH}`,
		);
	} catch (error) {
		console.error("Error crítico:", error);
	}
}

ejecutarConciliacion();

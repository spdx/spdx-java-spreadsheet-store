/*
 * SPDX-FileContributor: Arthit Suriyawongkul
 * SPDX-FileCopyrightText: 2026 SPDX Contributors
 * SPDX-FileType: SOURCE
 * SPDX-License-Identifier: Apache-2.0
 */
package org.spdx.spreadsheetstore.ods;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.function.Supplier;

import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.junit.Test;
import org.spdx.spreadsheetstore.SpreadsheetTestUtils;

import static org.junit.Assert.assertEquals;

/**
 * Row and cell bounds of ODS match XLS and XLSX for the same sequence of calls.
 */
public class RowApiParityTest {

	private static final int PROBE_ROWS = 7;

	private interface Layout {
		void build(Workbook workbook, Sheet sheet);
	}

	/** Bounds and existence of rows 0..PROBE_ROWS-1 and their cells */
	private static String snapshot(Sheet sheet) {
		StringBuilder sb = new StringBuilder();
		sb.append("first=").append(sheet.getFirstRowNum()).append(" last=").append(sheet.getLastRowNum());
		for (int i = 0; i < PROBE_ROWS; i++) {
			Row row = sheet.getRow(i);
			sb.append(" | row").append(i).append('=');
			if (row == null) {
				sb.append("null");
			} else {
				sb.append(row.getFirstCellNum()).append("..").append(row.getLastCellNum());
			}
		}
		return sb.toString();
	}

	/** Builds the layout on a new sheet in XLS, XLSX and ODS, and asserts all snapshots are equal. */
	private static void assertParity(Layout layout) {
		assertParity(layout, null);
	}

	/** As {@link #assertParity(Layout)}; a non-null change is applied after the workbook is written and reloaded. */
	private static void assertParity(Layout layout, Layout change) {
		String expected = null;
		for (Supplier<Workbook> factory : SpreadsheetTestUtils.WORKBOOK_FACTORIES) {
			try (Workbook workbook = factory.get()) {
				Sheet sheet = workbook.createSheet("S");
				layout.build(workbook, sheet);
				if (change != null) {
					Workbook reloaded = reload(workbook);
					sheet = reloaded.getSheet("S");
					change.build(reloaded, sheet);
				}
				String actual = snapshot(sheet);
				if (expected == null) {
					expected = actual;
				}
				assertEquals(workbook.getClass().getSimpleName(), expected, actual);
			} catch (java.io.IOException e) {
				throw new AssertionError(e);
			}
		}
	}

	private static Workbook reload(Workbook workbook) throws java.io.IOException {
		ByteArrayOutputStream out = new ByteArrayOutputStream();
		workbook.write(out);
		ByteArrayInputStream in = new ByteArrayInputStream(out.toByteArray());
		return workbook instanceof OdsWorkbook ? new OdsWorkbook(in) : WorkbookFactory.create(in);
	}

	private static void content(Sheet sheet, int row, int col) {
		Row r = sheet.getRow(row) != null ? sheet.getRow(row) : sheet.createRow(row);
		r.createCell(col).setCellValue("x");
	}

	@Test
	public void contiguousRows() {
		assertParity((wb, sheet) -> {
			for (int i = 0; i < 3; i++) {
				content(sheet, i, 0);
			}
		});
	}

	@Test
	public void emptySheet() {
		assertParity((wb, sheet) -> { });
	}

	@Test
	public void leadingAndTrailingRowsRemoved() {
		assertParity((wb, sheet) -> {
			for (int i = 0; i < PROBE_ROWS; i++) {
				sheet.createRow(i);
			}
			for (int i = 1; i <= 4; i++) {
				content(sheet, i, 0);
			}
			for (int i : new int[] {0, 1, 4, 5, 6}) { // leaves rows 2 and 3
				sheet.removeRow(sheet.getRow(i));
			}
		});
	}

	@Test
	public void allRowsRemoved() {
		assertParity((wb, sheet) -> {
			content(sheet, 0, 0);
			content(sheet, 1, 0);
			sheet.removeRow(sheet.getRow(1));
			sheet.removeRow(sheet.getRow(0));
		});
	}

	@Test
	public void loadedCellAndRowsRemovedOrReplaced() {
		assertParity(
				(wb, sheet) -> {
					CellStyle style = wb.createCellStyle();
					style.setAlignment(HorizontalAlignment.CENTER);
					for (int i = 0; i < 4; i++) {
						content(sheet, i, 0);
						content(sheet, i, 1);
						sheet.getRow(i).getCell(1).setCellStyle(style);
						sheet.getRow(i).createCell(2).setCellFormula("1+1");
					}
				},
				(wb, sheet) -> {
					Row row = sheet.getRow(0);
					row.removeCell(row.getCell(2));
					row.removeCell(row.getCell(1));
					sheet.createRow(1);
					sheet.removeRow(sheet.getRow(3));
				});
	}

	@Test
	public void cellBounds() {
		assertParity((wb, sheet) -> {
			content(sheet, 0, 1);
			content(sheet, 0, 2);
			content(sheet, 1, 5);
			sheet.createRow(2);
			sheet.getRow(2).createCell(3); // blank cell
			CellStyle style = wb.createCellStyle();
			style.setAlignment(HorizontalAlignment.CENTER);
			sheet.createRow(3).createCell(4).setCellStyle(style); // styled blank cell
		});
	}
}

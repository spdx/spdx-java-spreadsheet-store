/*
 * SPDX-FileContributor: Gary O'Neall
 * SPDX-FileContributor: Arthit Suriyawongkul
 * SPDX-FileCopyrightText: Copyright (c) 2020-2026 Source Auditor Inc.
 * SPDX-FileType: SOURCE
 * SPDX-License-Identifier: Apache-2.0
 * <p>
 *   Licensed under the Apache License, Version 2.0 (the "License");
 *   you may not use this file except in compliance with the License.
 *   You may obtain a copy of the License at
 * <p>
 *       https://www.apache.org/licenses/LICENSE-2.0
 * <p>
 *   Unless required by applicable law or agreed to in writing, software
 *   distributed under the License is distributed on an "AS IS" BASIS,
 *   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *   See the License for the specific language governing permissions and
 *   limitations under the License.
 */
package org.spdx.spreadsheetstore;

import java.util.Arrays;
import java.util.Collection;
import java.util.Date;
import java.util.Iterator;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Workbook;
import org.spdx.core.DefaultModelStore;
import org.spdx.core.InvalidSPDXAnalysisException;
import org.spdx.core.ModelRegistry;
import org.spdx.library.ModelCopyManager;
import org.spdx.library.model.v2.Checksum;
import org.spdx.library.model.v2.ExternalDocumentRef;
import org.spdx.library.model.v2.ModelObjectV2;
import org.spdx.library.model.v2.SpdxDocument;
import org.spdx.library.model.v2.SpdxModelFactoryCompatV2;
import org.spdx.library.model.v2.SpdxModelInfoV2_X;
import org.spdx.library.model.v2.enumerations.ChecksumAlgorithm;
import org.spdx.library.model.v3_0_1.SpdxModelInfoV3_0;
import org.spdx.storage.IModelStore;
import org.spdx.storage.IModelStore.IdType;
import org.spdx.storage.simple.InMemSpdxStore;

import junit.framework.TestCase;

/**
 * @author Gary O'Neall
 */
public class DocumentInfoSheetTest extends TestCase {

	private static final String DOCUMENT_URI = "http://spdx.org/test";
	IModelStore modelStore;
	ModelCopyManager copyManager;
	/* (non-Javadoc)
	 * @see junit.framework.TestCase#setUp()
	 */
	protected void setUp() throws Exception {
		super.setUp();
		modelStore = new InMemSpdxStore();
		copyManager = new ModelCopyManager();
		ModelRegistry.getModelRegistry().registerModel(new SpdxModelInfoV2_X());
		ModelRegistry.getModelRegistry().registerModel(new SpdxModelInfoV3_0());
		DefaultModelStore.initialize(modelStore, DOCUMENT_URI, copyManager);
	}

	/* (non-Javadoc)
	 * @see junit.framework.TestCase#tearDown()
	 */
	protected void tearDown() throws Exception {
		super.tearDown();
	}
	
	public void testCreate() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", 
				SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		String result = originsSheet.verify();
		if (result != null && !result.isEmpty()) {
			fail(result);
		}
	}

	/**
	 * Test method for {@link org.spdx.SpdxSpreadsheet.DocumentInfoSheet#setSPDXVersion(java.lang.String)}.
	 * @throws SpreadsheetException 
	 */
	
	public void testSetSPDXVersion() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		String spdxVersion = "2.0";
		originsSheet.setSPDXVersion(spdxVersion);
		assertEquals(spdxVersion, originsSheet.getSPDXVersion());
		spdxVersion = "2.2";
		originsSheet.setSPDXVersion(spdxVersion);
		assertEquals(spdxVersion, originsSheet.getSPDXVersion());
	}

	/**
	 * Test method for {@link org.spdx.SpdxSpreadsheet.DocumentInfoSheet#setCreatedBy(java.lang.String[])}.
	 */
	
	public void testSetCreatedBy() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		Collection<String> createdBys = Arrays.asList(new String[] {"Person: Gary O'Neall", "Tool: Source Auditor Scanner"});
		originsSheet.setCreatedBy(createdBys);
		compareStrings(createdBys, originsSheet.getCreatedBy());
		createdBys = Arrays.asList(new String[] {"Tool: FOSSOlogy"});
		originsSheet.setCreatedBy(createdBys);
		compareStrings(createdBys, originsSheet.getCreatedBy());
	}

	/**
	 * @param s1
	 * @param s2
	 */
	private void compareStrings(Collection<String> s1, Collection<String> s2) {
		assertEquals(s1.size(), s2.size());
		s1.forEach(s -> {
			if (!s2.contains(s)) {
				fail("Strings different.  Missing "+s);
			}
		});
	}

	public void testSetDataLicense() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		String licenseId = "CC0";
		originsSheet.setDataLicense(licenseId);
		assertEquals(licenseId, originsSheet.getDataLicense());
		licenseId = "GPL-2.0+";
		originsSheet.setDataLicense(licenseId);
		assertEquals(licenseId, originsSheet.getDataLicense());
	}

	public void testSetAuthorComments() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		String comment = "comment1";
		originsSheet.setAuthorComments(comment);
		assertEquals(comment, originsSheet.getAuthorComments());
		comment = "comment which is different";
		originsSheet.setAuthorComments(comment);
		assertEquals(comment, originsSheet.getAuthorComments());
	}

	public void testSetCreated() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		Date created = new Date();
		originsSheet.setCreated(created);
		assertEquals(created.toString(), originsSheet.getCreated().toString());
	}

	// Regression test: setCreated(null) must blank the cell, not NPE dereferencing a null Date.
	public void testSetCreatedNullAcrossFormats() throws SpreadsheetException {
		java.util.List<java.util.function.Supplier<Workbook>> workbookFactories = SpreadsheetTestUtils.WORKBOOK_FACTORIES;
		for (java.util.function.Supplier<Workbook> workbookFactory : workbookFactories) {
			Workbook wb = workbookFactory.get();
			DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
			DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
			originsSheet.setCreated(new Date());
			originsSheet.setCreated(null);
			assertEquals("[format=" + wb.getClass().getSimpleName() + "]", null, originsSheet.getCreated());
		}
	}

	public void testSetterKeepsOtherColumnsOfLoadedRows() throws SpreadsheetException {
		Collection<String> createdBys = Arrays.asList("Person: A", "Tool: B", "Organization: C");
		Collection<String> describes = Arrays.asList("SPDXRef-1", "SPDXRef-2", "SPDXRef-3");
		for (java.util.function.Supplier<Workbook> workbookFactory : SpreadsheetTestUtils.WORKBOOK_FACTORIES) {
			Workbook wb = workbookFactory.get();
			String format = "[format=" + wb.getClass().getSimpleName() + "]";
			DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
			DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager)
					.setCreatedBy(createdBys);
			// reopen: the last row is computed from the first column
			DocumentInfoSheet reopened = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
			reopened.setDocumentDescribes(describes);
			assertEquals(format, createdBys, reopened.getCreatedBy());
			assertEquals(format, describes, reopened.getDocumentContents());
		}
	}

	/** Values from before the update must not remain, in any order of calls. */
	public void testUpdatingLoadedSheetRemovesOldValues() throws SpreadsheetException {
		Collection<String> three = Arrays.asList("A", "B", "C");
		Collection<String> two = Arrays.asList("X", "Y");
		Collection<String> one = Arrays.asList("Z");
		for (java.util.function.Supplier<Workbook> workbookFactory : SpreadsheetTestUtils.WORKBOOK_FACTORIES) {
			Workbook wb = workbookFactory.get();
			String format = "[format=" + wb.getClass().getSimpleName() + "]";
			DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
			DocumentInfoSheet originsSheet = openOrigins(wb);
			originsSheet.setCreatedBy(three);
			originsSheet.setDocumentDescribes(three);

			originsSheet = openOrigins(wb);
			originsSheet.setDocumentDescribes(one);
			originsSheet.setCreatedBy(two);
			assertEquals(format, two, originsSheet.getCreatedBy());
			assertEquals(format, one, originsSheet.getDocumentContents());

			originsSheet = openOrigins(wb);
			originsSheet.setCreatedBy(java.util.Collections.emptyList());
			assertTrue(format, originsSheet.getCreatedBy().isEmpty());
			originsSheet.setCreatedBy(three);
			originsSheet.setDocumentDescribes(three);

			originsSheet = openOrigins(wb);
			originsSheet.clear();
			assertEquals(format, 0, originsSheet.getSheet().getLastRowNum());
			originsSheet.setDocumentDescribes(one);
			originsSheet.setCreatedBy(three);
			assertEquals(format, one, originsSheet.getDocumentContents());
		}
	}

	private DocumentInfoSheet openOrigins(Workbook wb) throws SpreadsheetException {
		return DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
	}

	public void testGetDocumentomment() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		String comment = "comment1";
		originsSheet.setDocumentComment(comment);
		assertEquals(comment, originsSheet.getDocumentComment());
		comment = "comment which is different";
		originsSheet.setDocumentComment(comment);
		assertEquals(comment, originsSheet.getDocumentComment());
	}

	public void testSetLicenseListVersion() throws SpreadsheetException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		String ver = "1.19";
		originsSheet.setLicenseListVersion(ver);
		assertEquals(ver, originsSheet.getLicenseListVersion());
		ver = "1.20";
		originsSheet.setLicenseListVersion(ver);
		assertEquals(ver, originsSheet.getLicenseListVersion());
	}
	
	public void testSetExternalDocumentRefs() throws InvalidSPDXAnalysisException {
		Workbook wb = new HSSFWorkbook();
		DocumentInfoSheet.create(wb, "Origins", DOCUMENT_URI);
		DocumentInfoSheet originsSheet = DocumentInfoSheet.openVersion(wb, "Origins", SpdxSpreadsheet.CURRENT_VERSION, modelStore, copyManager);
		SpdxDocument doc = SpdxModelFactoryCompatV2.createSpdxDocumentV2(modelStore, DOCUMENT_URI, new ModelCopyManager());
		String externalDocumentId1 = modelStore.getNextId(IdType.DocumentRef);
		String externalDocumentId2 = modelStore.getNextId(IdType.DocumentRef);
		String externalDocumentId3 = modelStore.getNextId(IdType.DocumentRef);
		String externalDocumentUri1 = "http://external1";
		String externalDocumentUri2 = "http://external2";
		String externalDocumentUri3 = "http://external3";
		Checksum checksum1 = doc.createChecksum(ChecksumAlgorithm.SHA1, "5e85a37701a7cfbd07a41b9e7b20b688bc090ede");
		Checksum checksum2 = doc.createChecksum(ChecksumAlgorithm.MD5, "afaea6bb0ae5b7fdb1d7d09d4268c9ba");
		Checksum checksum3 = doc.createChecksum(ChecksumAlgorithm.SHA1, "7e85a37701a7cfbd07a41b9e7b20b688bc090ede");
		ExternalDocumentRef ref1 = doc.createExternalDocumentRef(externalDocumentId1, externalDocumentUri1, 
				checksum1);
		ExternalDocumentRef ref2 = doc.createExternalDocumentRef(externalDocumentId2, externalDocumentUri2, 
				checksum2);
		ExternalDocumentRef ref3 = doc.createExternalDocumentRef(externalDocumentId3, externalDocumentUri3, 
				checksum3);
		Collection<ExternalDocumentRef> externalDocRefs = Arrays.asList(new ExternalDocumentRef[]{ref1, ref2, ref3});
		originsSheet.setExternalDocumentRefs(externalDocRefs);
		Collection<ExternalDocumentRef> result = originsSheet.getExternalDocumentRefs();
		assertModelObjectsEquiv(externalDocRefs, result);
	}

	private void assertModelObjectsEquiv(Collection<? extends ModelObjectV2> mo1,
			Collection<? extends ModelObjectV2> mo2) {
		assertEquals(mo1.size(), mo2.size());
		mo1.forEach(mo -> {
			boolean found = false;
			Iterator<? extends ModelObjectV2> iter = mo2.iterator();
			while (iter.hasNext() && !found) {
				try {
					if (iter.next().equivalent(mo)) {
						found = true;
					}
				} catch (InvalidSPDXAnalysisException e) {
					fail("Exception comparing: "+e.getMessage());
				}
			}
			if (!found) {
				fail("Compare failed - could not find equiv. to ID "+mo.getId());
			}
		});
	}
}

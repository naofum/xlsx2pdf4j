/*
 * Copyright 2026 Naofumi Fukue
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

package com.github.naofum.xlsx2pdf4j;

import com.github.naofum.xlsx2pdf4j.api.Docx2Pdf;
import com.github.naofum.xlsx2pdf4j.api.DocxConversionOptions;
import com.github.naofum.xlsx2pdf4j.api.DocxConversionResult;
import org.apache.pdfbox.Loader;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.graphics.form.PDFormXObject;
import org.apache.pdfbox.text.PDFTextStripper;
import org.junit.jupiter.api.Test;

import java.io.IOException;
import java.nio.file.Path;

import static org.assertj.core.api.Assertions.assertThat;

/**
 * Regression tests for the opt-in vector Word renderer.
 */
class DocxVectorOutputTest {

    @Test
    void writesFlowPagesAsVectorForms() throws Exception {
        Path pdf = Path.of("target", "docx-vector", "sample1.pdf");
        DocxConversionResult result = Docx2Pdf.convert(
                Path.of("testdata", "validation", "sample1.docx"), pdf,
                DocxConversionOptions.builder()
                        .dpi(72)
                        .vectorOutput(true)
                        .build());

        assertThat(result.pageCount()).isEqualTo(3);
        assertThat(result.warnings()).isEmpty();
        try (PDDocument document = Loader.loadPDF(pdf.toFile())) {
            for (int i = 0; i < document.getNumberOfPages(); i++) {
                assertThat(hasFormXObject(document.getPage(i))).isTrue();
            }
            assertThat(new PDFTextStripper().getText(document))
                    .contains("サービスのコンセプト");
        }
    }

    @Test
    void writesTablesAndTextAsVectorContent() throws Exception {
        Path pdf = Path.of("target", "docx-vector", "sample2.pdf");
        DocxConversionResult result = Docx2Pdf.convert(
                Path.of("testdata", "validation", "sample2.docx"), pdf,
                DocxConversionOptions.builder()
                        .dpi(72)
                        .vectorOutput(true)
                        .build());

        assertThat(result.pageCount()).isEqualTo(2);
        assertThat(result.warnings()).isEmpty();
        try (PDDocument document = Loader.loadPDF(pdf.toFile())) {
            assertThat(hasFormXObject(document.getPage(0))).isTrue();
            assertThat(hasFormXObject(document.getPage(1))).isTrue();
            assertThat(new PDFTextStripper().getText(document)).contains("機能比較");
        }
    }

    private static boolean hasFormXObject(PDPage page) throws IOException {
        PDResources resources = page.getResources();
        if (resources == null) {
            return false;
        }
        for (COSName name : resources.getXObjectNames()) {
            if (resources.getXObject(name) instanceof PDFormXObject) {
                return true;
            }
        }
        return false;
    }
}

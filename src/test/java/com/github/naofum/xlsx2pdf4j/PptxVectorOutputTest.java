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

import com.github.naofum.xlsx2pdf4j.api.Pptx2Pdf;
import com.github.naofum.xlsx2pdf4j.api.PptxConversionOptions;
import com.github.naofum.xlsx2pdf4j.api.PptxConversionResult;
import org.apache.pdfbox.Loader;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.graphics.PDXObject;
import org.apache.pdfbox.pdmodel.graphics.form.PDFormXObject;
import org.apache.pdfbox.text.PDFTextStripper;
import org.junit.jupiter.api.Test;

import java.io.IOException;
import java.nio.file.Path;

import static org.assertj.core.api.Assertions.assertThat;

/**
 * Regression tests for the opt-in vector PowerPoint renderer. Text and shapes
 * are written as PDF vector content; embedded images remain raster.
 */
class PptxVectorOutputTest {

    @Test
    void writesTextAndShapesAsVectorForms() throws Exception {
        Path pdf = Path.of("target", "pptx-vector", "sample1.pdf");

        PptxConversionResult result = Pptx2Pdf.convert(
                Path.of("testdata", "validation", "sample1.pptx"), pdf,
                PptxConversionOptions.builder()
                        .dpi(72)
                        .vectorOutput(true)
                        .build());

        assertThat(result.slideCount()).isEqualTo(1);
        assertThat(result.warnings()).isEmpty();
        try (PDDocument document = Loader.loadPDF(pdf.toFile())) {
            assertThat(hasFormXObject(document.getPage(0))).isTrue();
            assertThat(new PDFTextStripper().getText(document)).contains("タイトル");
        }
    }

    @Test
    void keepsEmbeddedImagesRasterWhileShapesAndChartsAreVector() throws Exception {
        Path pdf = Path.of("target", "pptx-vector", "sample2.pdf");

        PptxConversionResult result = Pptx2Pdf.convert(
                Path.of("testdata", "validation", "sample2.pptx"), pdf,
                PptxConversionOptions.builder()
                        .dpi(72)
                        .vectorOutput(true)
                        .build());

        assertThat(result.slideCount()).isEqualTo(3);
        assertThat(result.warnings()).isEmpty();
        try (PDDocument document = Loader.loadPDF(pdf.toFile())) {
            PDPage imageSlide = document.getPage(0);
            assertThat(hasFormXObject(imageSlide)).isTrue();
            assertThat(hasImageInsideForm(imageSlide)).isTrue();
            assertThat(hasFormXObject(document.getPage(1))).isTrue();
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

    private static boolean hasImageInsideForm(PDPage page) throws IOException {
        PDResources resources = page.getResources();
        if (resources == null) {
            return false;
        }
        for (COSName name : resources.getXObjectNames()) {
            PDXObject object = resources.getXObject(name);
            if (object instanceof PDFormXObject form && hasImage(form.getResources())) {
                return true;
            }
        }
        return false;
    }

    private static boolean hasImage(PDResources resources) {
        if (resources == null) {
            return false;
        }
        for (COSName name : resources.getXObjectNames()) {
            if (resources.isImageXObject(name)) {
                return true;
            }
        }
        return false;
    }
}

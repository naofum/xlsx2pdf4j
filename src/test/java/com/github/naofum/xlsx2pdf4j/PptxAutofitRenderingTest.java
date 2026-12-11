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
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.rendering.ImageType;
import org.apache.pdfbox.rendering.PDFRenderer;
import org.junit.jupiter.api.Test;

import java.awt.image.BufferedImage;
import java.nio.file.Path;

import static org.assertj.core.api.Assertions.assertThat;

/**
 * Ensures normAutofit keeps sample1's content above the page boundary in both
 * raster and vector PowerPoint output.
 */
class PptxAutofitRenderingTest {

    @Test
    void rasterContentDoesNotReachThePageBottom() throws Exception {
        assertBottomMargin(false);
    }

    @Test
    void vectorContentDoesNotReachThePageBottom() throws Exception {
        assertBottomMargin(true);
    }

    private void assertBottomMargin(boolean vector) throws Exception {
        Path pdf = Path.of("target", "pptx-autofit", vector ? "vector.pdf" : "raster.pdf");
        PptxConversionResult result = Pptx2Pdf.convert(
                Path.of("testdata", "validation", "sample1.pptx"), pdf,
                PptxConversionOptions.builder()
                        .dpi(100)
                        .vectorOutput(vector)
                        .build());

        assertThat(result.slideCount()).isEqualTo(1);
        assertThat(result.warnings()).isEmpty();
        try (PDDocument document = Loader.loadPDF(pdf.toFile())) {
            BufferedImage image = new PDFRenderer(document)
                    .renderImageWithDPI(0, 100, ImageType.RGB);
            int lastInk = lastInkRow(image);
            assertThat(lastInk)
                    .as("the last text line must leave a bottom margin")
                    .isPositive()
                    .isLessThan(image.getHeight() - 10);
        }
    }

    private static int lastInkRow(BufferedImage image) {
        for (int y = image.getHeight() - 1; y >= 0; y--) {
            for (int x = 0; x < image.getWidth(); x++) {
                int rgb = image.getRGB(x, y);
                int luminance = (((rgb >> 16) & 0xFF) + ((rgb >> 8) & 0xFF) + (rgb & 0xFF)) / 3;
                if (luminance < 220) {
                    return y;
                }
            }
        }
        return -1;
    }
}

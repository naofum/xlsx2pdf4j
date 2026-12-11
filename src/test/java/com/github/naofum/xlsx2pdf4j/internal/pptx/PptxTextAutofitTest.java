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

package com.github.naofum.xlsx2pdf4j.internal.pptx;

import org.apache.poi.sl.draw.Drawable;
import org.apache.poi.sl.usermodel.Insets2D;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.junit.jupiter.api.Test;

import java.awt.Graphics2D;
import java.awt.image.BufferedImage;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.assertj.core.api.Assertions.assertThat;

/**
 * Regression for PowerPoint's normAutofit values on sample1's content
 * placeholder. The substituted Noto font is taller than the original Meiryo,
 * so the text must be fitted using the actual Java2D metrics.
 */
class PptxTextAutofitTest {

    @Test
    void fitsTheContentPlaceholderInsideItsAnchor() throws Exception {
        try (XMLSlideShow presentation = new XMLSlideShow(
                Files.newInputStream(Path.of("testdata", "validation", "sample1.pptx")))) {
            var slide = presentation.getSlides().get(0);
            XSLFTextShape content = (XSLFTextShape) slide.getShapes().get(1);
            Insets2D insets = content.getInsets();
            double available = content.getAnchor().getHeight() - insets.top - insets.bottom;

            BufferedImage image = new BufferedImage(1, 1, BufferedImage.TYPE_INT_RGB);
            Graphics2D graphics = image.createGraphics();
            try {
                graphics.setRenderingHint(Drawable.FONT_HANDLER, new PptxFontManager());
                double before = content.getTextHeight(graphics);
                assertThat(before).isGreaterThan(available);

                PptxTextAutofit.apply(slide, graphics);

                assertThat(content.getTextHeight(graphics))
                        .isLessThanOrEqualTo(available + 1d);
            } finally {
                graphics.dispose();
            }
        }
    }
}

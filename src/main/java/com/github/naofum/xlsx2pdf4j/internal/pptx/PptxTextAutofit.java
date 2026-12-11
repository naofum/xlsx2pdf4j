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

import org.apache.poi.sl.usermodel.Insets2D;
import org.apache.poi.xddf.usermodel.text.XDDFNormalAutoFit;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import org.apache.poi.xslf.usermodel.XSLFTextShape;

import java.awt.Graphics2D;
import java.awt.geom.Rectangle2D;
import java.util.ArrayList;
import java.util.List;

/**
 * Applies PowerPoint's normal autofit to text shapes before rendering.
 *
 * <p>POI exposes the already-scaled run size and line spacing, but its
 * measurement path does not always use them. This class first makes those
 * values explicit and then shrinks the text further when the substituted
 * font metrics are taller than the original PowerPoint font. The resulting
 * layout stays inside the shape and, for the common case, inside the slide.
 */
final class PptxTextAutofit {

    private static final double MIN_SCALE = 0.25;
    private static final int SEARCH_STEPS = 6;

    private PptxTextAutofit() {
    }

    static void apply(XSLFSlide slide, Graphics2D measurementGraphics) {
        for (XSLFShape shape : slide.getShapes()) {
            apply(shape, measurementGraphics);
        }
    }

    private static void apply(XSLFShape shape, Graphics2D measurementGraphics) {
        if (shape instanceof XSLFGroupShape group) {
            for (XSLFShape child : group.getShapes()) {
                apply(child, measurementGraphics);
            }
            return;
        }
        if (!(shape instanceof XSLFTextShape text) || text.getTextBody() == null
                || text.getTextBody().getBodyProperties() == null) {
            return;
        }
        var autoFit = text.getTextBody().getBodyProperties().getAutoFit();
        if (!(autoFit instanceof XDDFNormalAutoFit normal)) {
            return;
        }
        double fontScale = normal.getFontScale() / 100000d;
        double lineScale = 1d - normal.getLineSpaceReduction() / 100000d;
        if (fontScale >= 1d && lineScale >= 1d) {
            return;
        }
        Rectangle2D anchor = text.getAnchor();
        if (anchor == null || anchor.getWidth() <= 0 || anchor.getHeight() <= 0) {
            return;
        }
        Insets2D insets = text.getInsets();
        double available = anchor.getHeight()
                - (insets == null ? 0 : insets.top + insets.bottom)
                - 1d;
        if (available <= 1d) {
            return;
        }

        List<RunScale> runs = new ArrayList<>();
        List<ParagraphScale> paragraphs = new ArrayList<>();
        for (XSLFTextParagraph paragraph : text.getTextParagraphs()) {
            Double spacing = paragraph.getLineSpacing();
            if (spacing == null) {
                spacing = 100d * Math.max(0.1d, lineScale);
            }
            if (spacing > 0) {
                paragraph.setLineSpacing(spacing);
                paragraphs.add(new ParagraphScale(paragraph, spacing));
            }
            Double defaultSize = paragraph.getDefaultFontSize();
            for (XSLFTextRun run : paragraph.getTextRuns()) {
                Double size = run.getFontSize();
                if (size == null && defaultSize != null) {
                    size = defaultSize * Math.max(0.1d, fontScale);
                }
                if (size != null && size > 0) {
                    run.setFontSize(size);
                    runs.add(new RunScale(run, size));
                }
            }
        }
        if (runs.isEmpty()) {
            return;
        }

        double height = text.getTextHeight(measurementGraphics);
        if (height <= available) {
            return;
        }

        // Find the largest uniform scale that still fits the shape.
        double low = MIN_SCALE;
        double high = 1d;
        for (int i = 0; i < SEARCH_STEPS; i++) {
            double middle = (low + high) / 2d;
            applyScale(runs, paragraphs, middle);
            if (text.getTextHeight(measurementGraphics) <= available) {
                low = middle;
            } else {
                high = middle;
            }
        }
        applyScale(runs, paragraphs, low);
    }

    private static void applyScale(List<RunScale> runs, List<ParagraphScale> paragraphs,
                                   double factor) {
        for (RunScale run : runs) {
            run.run().setFontSize(Math.max(1d, run.size() * factor));
        }
        for (ParagraphScale paragraph : paragraphs) {
            paragraph.paragraph().setLineSpacing(Math.max(1d, paragraph.spacing() * factor));
        }
    }

    private record RunScale(XSLFTextRun run, double size) {
    }

    private record ParagraphScale(XSLFTextParagraph paragraph, double spacing) {
    }
}

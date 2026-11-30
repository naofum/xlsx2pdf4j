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

package com.github.naofum.xlsx2pdf4j.internal.drawingml;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilderFactory;
import java.io.IOException;
import java.io.InputStream;
import java.util.HashMap;
import java.util.Map;

/**
 * Presets rendered from the ECMA-376 {@code presetShapeDefinitions.xml}
 * guide and path definitions instead of hand-written approximations.
 */
public final class PresetDefinitions {

    private static final String RESOURCE = "/presets/ribbons.xml";

    private static final Map<PresetShape, String> NAMES = Map.of(
            PresetShape.RIBBON, "ribbon",
            PresetShape.RIBBON_2, "ribbon2",
            PresetShape.ELLIPSE_RIBBON, "ellipseRibbon",
            PresetShape.ELLIPSE_RIBBON_2, "ellipseRibbon2",
            PresetShape.LEFT_RIGHT_RIBBON, "leftRightRibbon",
            PresetShape.VERTICAL_SCROLL, "verticalScroll",
            PresetShape.HORIZONTAL_SCROLL, "horizontalScroll");

    private static volatile Map<String, Element> definitions;

    private PresetDefinitions() {
    }

    public static boolean isDefined(PresetShape preset) {
        return preset != null && NAMES.containsKey(preset);
    }

    /**
     * Builds the geometry for {@code preset}, or returns null when the preset
     * has no ECMA-376 definition bundled.
     */
    public static CustomGeometry create(PresetShape preset, double x, double y,
                                        double w, double h, ShapeAdjustments adj) {
        String name = preset == null ? null : NAMES.get(preset);
        if (name == null || w <= 0 || h <= 0) {
            return null;
        }
        Element definition = load().get(name);
        return definition == null ? null
                : CustomGeometryParser.parsePreset(definition, x, y, w, h, adj);
    }

    private static Map<String, Element> load() {
        Map<String, Element> loaded = definitions;
        if (loaded == null) {
            synchronized (PresetDefinitions.class) {
                loaded = definitions;
                if (loaded == null) {
                    loaded = read();
                    definitions = loaded;
                }
            }
        }
        return loaded;
    }

    private static Map<String, Element> read() {
        Map<String, Element> result = new HashMap<>();
        try (InputStream in = PresetDefinitions.class.getResourceAsStream(RESOURCE)) {
            if (in == null) {
                return result;
            }
            DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
            factory.setNamespaceAware(true);
            factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
            factory.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
            Document document = factory.newDocumentBuilder().parse(in);
            for (Node node = document.getDocumentElement().getFirstChild();
                 node != null; node = node.getNextSibling()) {
                if (node instanceof Element element) {
                    result.put(element.getLocalName(), element);
                }
            }
        } catch (IOException | javax.xml.parsers.ParserConfigurationException
                 | org.xml.sax.SAXException e) {
            throw new IllegalStateException("Cannot read " + RESOURCE, e);
        }
        return result;
    }
}

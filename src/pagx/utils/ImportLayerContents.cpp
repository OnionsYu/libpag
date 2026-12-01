/////////////////////////////////////////////////////////////////////////////////////////////////
//
//  Tencent is pleased to support the open source community by making libpag available.
//
//  Copyright (C) 2026 Tencent. All rights reserved.
//
//  Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file
//  except in compliance with the License. You may obtain a copy of the License at
//
//      http://www.apache.org/licenses/LICENSE-2.0
//
//  unless required by applicable law or agreed to in writing, software distributed under the
//  license is distributed on an "as is" basis, without warranties or conditions of any kind,
//  either express or implied. see the license for the specific language governing permissions
//  and limitations under the license.
//
/////////////////////////////////////////////////////////////////////////////////////////////////

#include "pagx/utils/ImportLayerContents.h"
#include <cmath>
#include "base/utils/MathUtil.h"
#include "pagx/PAGXDocument.h"
#include "pagx/nodes/Group.h"
#include "pagx/utils/VerifyUtils.h"

namespace pagx {

// A Group's position/scale/rotation fields can represent a matrix whose axes remain orthogonal.
// Compare the normalized axis dot product so the result does not depend on the matrix scale.
// Degenerate axes are kept as Layers because the decomposition below cannot recover their rotation.
static bool CanDowngradeMatrixToGroup(const Matrix& matrix) {
  float xLength = std::hypot(matrix.a, matrix.b);
  float yLength = std::hypot(matrix.c, matrix.d);
  if (pag::FloatNearlyZero(xLength) || pag::FloatNearlyZero(yLength)) {
    return false;
  }
  float normalizedDot =
      (matrix.a / xLength) * (matrix.c / yLength) + (matrix.b / xLength) * (matrix.d / yLength);
  return pag::FloatNearlyZero(normalizedDot);
}

void AdoptImportContents(PAGXDocument* doc, Layer* layer, PAGXDocument* svgDoc,
                         const std::string& resolvedFromDesc) {
  // A previously applied layout mounts the inline import as a sub-document; detach it before
  // flattening so the layer renders the flattened contents instead of the composition reference.
  doc->detachInlineImport(layer);

  // Update Layer dimensions from source. Keep existing absolute or percentage values untouched.
  if (std::isnan(layer->width) && std::isnan(layer->percentWidth) && svgDoc->width > 0) {
    layer->width = svgDoc->width;
  }
  if (std::isnan(layer->height) && std::isnan(layer->percentHeight) && svgDoc->height > 0) {
    layer->height = svgDoc->height;
  }

  // Collect the effective element layers from the conversion result. Root elements (e.g. <svg>)
  // become wrapper Layers whose actual content is in their children. If such a wrapper is a plain
  // shell (no own contents, no extra attributes), unwrap it and use its children as the effective
  // element layers. Otherwise, keep the wrapper itself.
  std::vector<Layer*> elementLayers;
  for (auto* svgLayer : svgDoc->layers) {
    bool isPlainWrapper =
        IsLayerShell(svgLayer) && svgLayer->contents.empty() && !svgLayer->children.empty();
    if (isPlainWrapper) {
      for (auto* child : svgLayer->children) {
        elementLayers.push_back(child);
      }
    } else {
      elementLayers.push_back(svgLayer);
    }
  }

  // Determine how to embed element layers into the parent layer.
  // - Single clean layer (no extra attributes): unpack its contents directly.
  // - Multiple layers, all downgradable to Group: wrap each in a Group for painter isolation.
  // - Otherwise: keep ALL as child Layers (partial downgrade forbidden — contents render behind
  //   children, so mixing would change the paint order).
  bool canUnpack = false;
  bool canDowngradeAll = false;
  if (elementLayers.size() == 1) {
    auto* single = elementLayers[0];
    canUnpack = IsLayerShell(single) && single->children.empty();
  } else if (elementLayers.size() > 1) {
    canDowngradeAll = true;
    for (auto* el : elementLayers) {
      if (!el->children.empty() || HasLayerOnlyFeatures(el) ||
          !CanDowngradeMatrixToGroup(el->matrix)) {
        canDowngradeAll = false;
        break;
      }
    }
  }

  if (canUnpack) {
    for (auto* element : elementLayers[0]->contents) {
      layer->contents.push_back(element);
    }
  } else if (canDowngradeAll) {
    // Wrap every element layer uniformly in its own Group so sibling shapes stay at the same
    // depth (peer Groups), preserving the source hierarchy. Flattening only the first layer's
    // contents while wrapping the rest would break that symmetry and is unnecessary — a trailing
    // painter is isolated by its enclosing Group either way. Structurally, this uses the same
    // all-siblings Group strategy as PAGXOptimizer::DowngradeShellChildren, while also supporting
    // transformable non-identity matrices here.
    for (auto* elemLayer : elementLayers) {
      if (elemLayer->contents.empty() && elemLayer->customData.empty()) {
        continue;
      }
      auto m = elemLayer->matrix;
      auto* group = doc->makeNode<Group>();
      group->elements = std::move(elemLayer->contents);
      group->customData = std::move(elemLayer->customData);
      group->sourceLine = elemLayer->sourceLine;
      if (!elemLayer->matrix.isIdentity()) {
        group->position = {m.tx, m.ty};
        if (m.a != 1 || m.b != 0 || m.c != 0 || m.d != 1) {
          float sx = std::sqrt(m.a * m.a + m.b * m.b);
          float sy = std::sqrt(m.c * m.c + m.d * m.d);
          float det = m.a * m.d - m.b * m.c;
          if (det < 0) {
            sy = -sy;
          }
          float rot = pag::RadiansToDegrees(std::atan2(m.b, m.a));
          group->scale = {sx, sy};
          group->rotation = rot;
        }
      }
      layer->contents.push_back(group);
    }
  } else {
    for (auto* elemLayer : elementLayers) {
      layer->children.push_back(elemLayer);
    }
  }

  // Transfer ownership of all nodes from the imported document to the target document.
  // adoptNodes() renames the auto-numbered importer ids (image1, path1, ...) first: they collide
  // across separately resolved SVGs and with the host document's own ids, and adopting them
  // unrenamed would report duplicates or hijack the host's "@id" references.
  // adoptNodes() drains svgDoc, so its layer list goes with the nodes.
  doc->adoptNodes(*svgDoc);

  // Clear import fields and set resolved marker.
  layer->importDirective = {};
  layer->importDirective.resolvedFrom = resolvedFromDesc;
}

}  // namespace pagx

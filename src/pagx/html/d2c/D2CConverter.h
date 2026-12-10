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

#pragma once

#include <unordered_map>
#include <unordered_set>
#include "pagx/HTMLD2COptions.h"
#include "pagx/PAGXDocument.h"
#include "pagx/html/d2c/D2CNode.h"
#include "pagx/nodes/Group.h"
#include "pagx/nodes/TextBox.h"

namespace pagx::d2c {

const std::string& Metadata(const Node* node, const std::string& key);
template <typename T>
const T* First(const std::vector<Element*>& elements, NodeType type) {
  for (auto* element : elements) {
    if (element && element->nodeType() == type) return static_cast<const T*>(element);
  }
  return nullptr;
}

bool FlowItem(const Layer* layer);
bool Translation(const Matrix& matrix);
Rect MapBounds(const Matrix& matrix, const Rect& bounds);
std::optional<Rect> GeometryBounds(const Element* element);
std::string Number(double value, int precision = 2);
std::string Pixels(double value);
std::string MatrixCSS(const Matrix& matrix);

struct Child {
  const Layer* layer = nullptr;
  bool inLayout = false;
};
struct Expanded {
  std::vector<Child> children = {};
  const Layer* layout = nullptr;
  bool clip = false;
};
struct Stats {
  size_t text = 0;
  size_t images = 0;
  size_t graphics = 0;
  float font = 0;
};

class Converter {
 public:
  Converter(const PAGXDocument& document, const HTMLD2COptions& options);
  std::vector<Frame> frames(std::string* error);
  Rect localBounds(const Layer* layer);
  Rect parentBounds(const Layer* layer, bool maskAware = false);
  const Expanded& expand(const Layer* layer);
  Matrix placement(const Layer* layer) const;
  bool visible(const Layer* layer) const;
  bool designSource() const {
    return design;
  }
  size_t conflicts = 0;
  size_t occludedCount() const {
    return occluded.size();
  }

 private:
  const PAGXDocument& doc;
  const HTMLD2COptions& options;
  bool design = false;
  std::unordered_set<const Layer*> masks = {};
  std::unordered_set<const Layer*> occluded = {};
  std::unordered_map<const Layer*, Expanded> expanded = {};
  std::unordered_map<const Layer*, Rect> bounds = {};
  std::unordered_map<const Layer*, Rect> extents = {};
  Rect subtreeExtent(const Layer* layer);
  void cull();
};

}  // namespace pagx::d2c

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

#include "base/PAGTest.h"
#include "pagx/PAGXImporter.h"
#include "pagx/html/d2c/D2CConverter.h"

namespace pag {
using namespace pagx::d2c;

CLI_TEST(PAGXHTMLD2CTest, SelectSceneFramesInOrder) {
  auto doc = pagx::PAGXImporter::FromXML(R"(<pagx width="2000" height="1200">
    <Resources><Composition id="unused"><Layer name="resource" data-node-type="15"/></Composition></Resources>
    <Layer><Layer name="__layout" layout="vertical"><Layer name="Board/A" width="375" height="500" data-node-type="15"/>
    <Layer name="Board:A" width="900" height="600" data-node-type="4"/>
    <Layer name="hidden" width="800" height="600" visible="false" data-node-type="15"/></Layer></Layer></pagx>)");
  ASSERT_TRUE(doc);
  doc->applyLayout();
  pagx::HTMLD2COptions options;
  Converter converter(*doc, options);
  auto frames = converter.frames(nullptr);
  ASSERT_EQ(frames.size(), 2u);
  EXPECT_EQ(frames[0].name, "Board/A");
  EXPECT_EQ(frames[0].bounds.width, 375);
  EXPECT_EQ(frames[1].index, 2u);
  options.frameIndex = 2;
  EXPECT_EQ(converter.frames(nullptr).front().name, "Board:A");
}

CLI_TEST(PAGXHTMLD2CTest, PlainDocumentUsesWholeCanvas) {
  auto doc = pagx::PAGXImporter::FromXML(R"(<pagx width="840" height="400">
    <Layer><Text text="hello"/></Layer><Layer><Rectangle size="8,4"/><Fill color="#123456"/></Layer></pagx>)");
  ASSERT_TRUE(doc);
  doc->applyLayout();
  pagx::HTMLD2COptions options;
  Converter converter(*doc, options);
  auto frames = converter.frames(nullptr);
  ASSERT_EQ(frames.size(), 1u);
  EXPECT_EQ(frames[0].layer, nullptr);
  EXPECT_EQ(frames[0].bounds.height, 400);
}

CLI_TEST(PAGXHTMLD2CTest, OcclusionRequiresActualOpaqueGeometry) {
  auto doc = pagx::PAGXImporter::FromXML(R"(<pagx width="100" height="100"><Layer>
    <Layer id="covered"><Rectangle size="10,10" position="10,10"/><Fill color="#FF0000"/></Layer>
    <Layer id="outside" x="65"><Rectangle size="5,5" position="5,5"/><Fill color="#00FF00"/></Layer>
    <Layer width="100" height="100"><Rectangle size="20,20" position="10,10"/><Fill color="#000000"/></Layer>
    </Layer></pagx>)");
  ASSERT_TRUE(doc);
  doc->applyLayout();
  pagx::HTMLD2COptions options;
  Converter converter(*doc, options);
  EXPECT_FALSE(converter.visible(doc->findNode<pagx::Layer>("covered")));
  EXPECT_TRUE(converter.visible(doc->findNode<pagx::Layer>("outside")));
}
}  // namespace pag

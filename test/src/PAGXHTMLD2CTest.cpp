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

#include <filesystem>
#include <fstream>
#include "base/PAGTest.h"
#include "cli/CommandExport.h"
#include "pagx/HTMLExporter.h"
#include "pagx/PAGXImporter.h"
#include "pagx/html/d2c/D2CConverter.h"
#include "utils/CliTestUtils.h"
#include "utils/PAGXImageTestUtils.h"
#include "utils/PAGXTestUtils.h"
#include "utils/ProjectPath.h"
#include "utils/ZipTestUtils.h"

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

CLI_TEST(PAGXHTMLD2CTest, InferredRowsAndSemanticHeading) {
  D2CNode page;
  page.box = {0, 0, 240, 150};
  for (auto r :
       {pagx::Rect{10, 10, 50, 40}, pagx::Rect{70, 10, 50, 40}, pagx::Rect{10, 70, 160, 25}}) {
    D2CNode text;
    text.kind = Kind::Text;
    text.box = r;
    text.runs.emplace_back();
    text.runs[0].size = r.height;
    text.runs[0].text = "readable";
    page.children.push_back(std::move(text));
  }
  pagx::HTMLD2CFrameReport report;
  Flowify(page, true, report);
  Annotate(page);
  ASSERT_TRUE(page.layout);
  ASSERT_EQ(page.children.size(), 1u);
  auto& inset = page.children[0];
  ASSERT_EQ(inset.name, "__content");
  ASSERT_EQ(inset.children.size(), 2u);
  auto& row = inset.children[0];
  ASSERT_TRUE(row.layout && row.layout->row);
  ASSERT_EQ(row.children.size(), 2u);
  EXPECT_EQ(row.children[0].tag, "h1");
  EXPECT_EQ(row.children[1].tag, "h2");
  EXPECT_EQ(row.children[1].marginLeft, 10);
  EXPECT_EQ(inset.children[1].marginTop, 20);
}

CLI_TEST(PAGXHTMLD2CTest, ClippedOverlapPreservesSourceOrderAndHeight) {
  D2CNode box;
  box.box = {0, 0, 100, 50};
  box.clip = true;
  D2CNode a;
  a.kind = Kind::Text;
  a.name = "one";
  a.box = {0, 0, 90, 70};
  D2CNode b = a;
  b.name = "two";
  b.box.x = 10;
  box.children = {a, b};
  pagx::HTMLD2CFrameReport report;
  Flowify(box, false, report);
  EXPECT_FALSE(box.layout);
  EXPECT_FALSE(box.paddingTop);
  EXPECT_EQ(box.children[0].name, "one");
  EXPECT_EQ(box.children[1].name, "two");
  EXPECT_FALSE(report.diagnostics.empty());
}

CLI_TEST(PAGXHTMLD2CTest, SharedCompositionRetainsBothTextInstances) {
  auto doc = pagx::PAGXImporter::FromXML(R"(<pagx width="320" height="160"><Resources>
    <Composition id="card" width="130" height="50"><Layer width="130" height="50"><Text text="Hello 世界" fontSize="30"/><Fill color="#432100"/></Layer></Composition></Resources>
    <Layer composition="@card" width="130" height="50"/><Layer composition="@card" x="150" width="130" height="50"/></pagx>)");
  ASSERT_TRUE(doc);
  doc->applyLayout();
  pagx::HTMLD2COptions opts;
  Converter cv(*doc, opts);
  pagx::HTMLD2CFrameReport report;
  auto page = cv.buildPage(cv.frames(nullptr).front(), report);
  size_t matches = 0;
  std::function<void(const D2CNode&)> visit = [&](auto& n) {
    if (n.plainText() == "Hello 世界") ++matches;
    for (auto& c : n.children) visit(c);
  };
  visit(page);
  EXPECT_EQ(matches, 2u);
}
CLI_TEST(PAGXHTMLD2CTest, FileNamesAndSingleFrameSelection) {
  auto doc = pagx::PAGXImporter::FromXML(R"(<pagx width="800" height="400">
    <Layer name="Board/A" data-node-type="15" width="750" height="400"/>
    <Layer name="Board:A" data-node-type="15" width="751" height="400"/></pagx>)");
  ASSERT_TRUE(doc);
  const auto dir = ProjectPath::Absolute("test/out/D2CSelection");
  pagx::HTMLD2COptions opts;
  pagx::HTMLD2CReport report;
  std::string error;
  auto fragment = [&]() {
    return pagx::HTMLExporter::ToD2CHTML(*doc, dir, pagx::HTMLOutputMode::Fragment, opts, &report,
                                         &error);
  };
  EXPECT_TRUE(fragment().empty());
  EXPECT_NE(error.find("2='Board:A'"), std::string::npos);
  std::vector<std::string> paths;
  ASSERT_TRUE(pagx::HTMLExporter::ToD2CFiles(*doc, dir + "/p.html", opts, &paths, &report, &error))
      << error;
  ASSERT_EQ(paths.size(), 2u);
  ASSERT_EQ(report.frames.size(), 2u);
  EXPECT_NE(paths[0], paths[1]);
  EXPECT_TRUE(std::filesystem::is_regular_file(paths[1]));
  EXPECT_EQ(report.frames[0].fit, pagx::HTMLD2CFit::Rem);
  EXPECT_EQ(report.frames[1].fit, pagx::HTMLD2CFit::Scale);
  opts.frameIndex = 1;
  opts.scopeId = "widgetA";
  auto html = fragment();
  ASSERT_FALSE(html.empty()) << error;
  EXPECT_NE(html.find("[data-pagx-d2c=\"widgetA\"] .page"), std::string::npos);
  EXPECT_NE(html.find("100cqw"), std::string::npos);
  EXPECT_EQ(html.find("html{"), std::string::npos);
  EXPECT_EQ(fragment(), html);
  opts.frameName = "missing";
  EXPECT_TRUE(fragment().empty());
  EXPECT_FALSE(error.empty());
}
CLI_TEST(PAGXHTMLD2CTest, MissingHashAndEmbeddedZipResource) {
  auto doc = pagx::PAGXImporter::FromXML(R"(<pagx width="300" height="150"><Resources>
    <Image id="pic" source="hash:abcdef12"/></Resources><Layer id="2:3" name="photo" width="32" height="32" data-component-id="cover">
    <Rectangle size="32,32" position="16,16"/><Fill><ImagePattern image="@pic"/></Fill></Layer></pagx>)");
  ASSERT_TRUE(doc);
  pagx::HTMLD2CReport report;
  std::string error;
  std::unordered_map<std::string, std::string> entries;
  auto archive = [&]() {
    entries.clear();
    auto data = pagx::HTMLExporter::ToD2CData(*doc, {}, &report, &error);
    return data && ExtractZipEntries(data.get(), &entries, &error);
  };
  ASSERT_TRUE(archive()) << error;
  auto html = entries.at("index.html");
  EXPECT_NE(html.find("data-node-id=\"2:3\""), std::string::npos);
  EXPECT_NE(html.find("data-src=\"hash:abcdef12\""), std::string::npos);
  EXPECT_NE(html.find("data-comp-id=\"cover\""), std::string::npos);
  EXPECT_EQ(entries.size(), 1u);
  auto* input = MakeTestPNGImage(doc.get());
  ASSERT_TRUE(doc->loadFileData("hash:abcdef12", input->data));
  ASSERT_TRUE(archive()) << error;
  ASSERT_EQ(entries.size(), 2u);
  for (auto& kv : entries)
    if (kv.first != "index.html") {
      EXPECT_EQ(kv.first.find("assets/"), 0u);
      EXPECT_NE(entries.at("index.html").find("src=\"" + kv.first + "\""), std::string::npos);
      EXPECT_EQ(kv.second.size(), input->data->size());
    }
  EXPECT_EQ(report.frames.front().placeholders, 0u);
}

CLI_TEST(PAGXHTMLD2CTest, LocalAssetAndFailedPublication) {
  namespace fs = std::filesystem;
  auto doc = pagx::PAGXImporter::FromXML(
      R"(<pagx width="400" height="300"><Resources><Image id="file" source="hash:abcd1234"/>
    </Resources><Layer width="80" height="64"><Rectangle size="80,64"/><Fill><ImagePattern image="@file"/></Fill></Layer></pagx>)");
  ASSERT_TRUE(doc);
  fs::path dir = ProjectPath::Absolute("test/out/D2CAssets");
  fs::create_directories(dir / "original");
  auto bytes = MakeTestPNGImage(doc.get())->data;
  std::ofstream image(dir / "original" / "ABCD1234.png", std::ios::binary);
  image.write(reinterpret_cast<const char*>(bytes->bytes()), bytes->size());
  image.close();
  pagx::HTMLD2COptions opts;
  opts.assetsDirectory = (dir / "original").string();
  std::string error;
  pagx::HTMLD2CReport report;
  auto exportTo = [&](fs::path path) {
    return pagx::HTMLExporter::ToD2CHTML(*doc, path.string(), pagx::HTMLOutputMode::FullDocument,
                                         opts, &report, &error);
  };
  auto html = exportTo(dir / "page #");
  ASSERT_NE(html.find("<img "), std::string::npos) << error;
  EXPECT_NE(html.find("src=\"page%20%23/"), std::string::npos);
  std::ofstream(dir / "occupied") << "existing";
  EXPECT_TRUE(exportTo(dir / "occupied").empty());
  EXPECT_FALSE(error.empty());
  EXPECT_TRUE(report.frames.empty());
}
CLI_TEST(PAGXHTMLD2CTest, ExportCommandDispatchAndValidation) {
  namespace fs = std::filesystem;
  fs::path dir = ProjectPath::Absolute("test/out/D2CCli");
  fs::create_directories(dir);
  auto src = (dir / "design.pagx").string();
  auto dst = (dir / "page.html").string();
  std::ofstream(src)
      << R"(<pagx width="375" height="160"><Layer><Text text="Design"/></Layer></pagx>)";
  auto run = [&](std::vector<std::string> flags) {
    std::vector<std::string> args = {"export", "--input", src, "--output", dst};
    args.insert(args.end(), flags.begin(), flags.end());
    return CallRun(pagx::cli::RunExport, std::move(args));
  };
  ASSERT_EQ(run({"--html-profile", "d2c", "--html-fit", "vw", "--html-names", "--html-report"}), 0);
  EXPECT_NE(ReadTextFile(dst).find("var(--u)"), std::string::npos);
  EXPECT_NE(run({"--html-fit", "rem"}), 0);
  EXPECT_NE(run({"--format", "svg", "--html-profile", "d2c"}), 0);
  EXPECT_NE(run({"--html-profile", "d2c", "--html-frame-index", "0"}), 0);
  EXPECT_NE(run({"--html-profile", "d2c", "--html-fit", "missing"}), 0);
  EXPECT_NE(run({"--html-profile", "d2c", "--html-frame", "unmatched"}), 0);
}
}  // namespace pag

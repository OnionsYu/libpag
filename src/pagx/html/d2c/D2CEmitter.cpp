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

#include "pagx/html/d2c/D2CEmitter.h"
#include <algorithm>
#include <regex>
#include "pagx/html/HTMLBuilder.h"
#include "pagx/nodes/Image.h"

namespace pagx::d2c {
namespace {
std::string Attr(const char* name, const std::string& value) {
  return " " + std::string(name) + "=\"" + HTMLBuilder::EscapeAttr(value) + "\"";
}
std::string ViewBox(const Rect& box) {
  return Number(box.x, 3) + " " + Number(box.y, 3) + " " + Number(box.width, 3) + " " +
         Number(box.height, 3);
}
std::string FitScript(HTMLD2CFit fit, float width, bool fragment) {
  if (fit != HTMLD2CFit::Scale && fit != HTMLD2CFit::Zoom) return {};
  std::string js =
      "<script>(function(){const "
      "host=document.currentScript.parentElement,p=host.querySelector('.page'),r=p.parentElement;"
      "function fit(){const k=Math.min(1,";
  js += fragment ? "host.clientWidth" : "document.documentElement.clientWidth";
  js += "/" + Number(width) + ");";
  js +=
      fit == HTMLD2CFit::Zoom
          ? "p.style.zoom=k;"
          : "p.style.transform=k<1?'scale('+k+')':'';r.style.height=k<1?p.offsetHeight*k+'px':'';";
  js += "}fit();if(window.ResizeObserver){const obs=new ResizeObserver(fit);obs.observe(";
  js += fragment ? "host" : "document.documentElement";
  js += ");obs.observe(p)}else{addEventListener('resize',fit)}})();</script>\n";
  return js;
}
}  // namespace
std::string StableId(const std::string& value) {
  uint64_t hash = 14695981039346656037ULL;
  for (unsigned char c : value) {
    hash ^= c;
    hash *= 1099511628211ULL;
  }
  return std::to_string(hash);
}
void Emitter::prepare(const D2CNode& page) {
  std::map<std::string, size_t> counts;
  std::vector<std::string> order;
  std::function<void(const D2CNode&)> visit = [&](const D2CNode& n) {
    if (!n.runs.empty()) {
      auto& family = n.runs[n.baseRun].family;
      if (!family.empty() && ++counts[family] == 1) order.push_back(family);
    }
    if (!n.component.empty() && (n.kind == Kind::Box || n.kind == Kind::Placeholder))
      ++components[n.component];
    for (auto& c : n.children) visit(c);
  };
  visit(page);
  size_t best = 0;
  for (auto& f : order)
    if (counts[f] > best) {
      best = counts[f];
      dominant = f;
    }
  origin = page.pageOffset;
}
std::string Emitter::classFor(const std::string& hint, const Style& style) {
  if (style.empty()) return {};
  auto [entry, inserted] = names.emplace(style, "");
  if (!inserted) return entry->second;
  auto base = SlugClass(hint);
  if (base.empty()) base = "x";
  static const std::set<std::string> reserved = {"page",   "page-wrap", "ph",
                                                 "ph-img", "ph-icon",   "sprite"};
  if (reserved.count(base)) base = "c-" + base;
  auto& count = suffix[base];
  std::string name;
  do {
    ++count;
    name = count == 1 ? base : base + "-" + std::to_string(count);
  } while (!usedNames.insert(name).second);
  entry->second = name;
  rules.emplace_back(name, style);
  return name;
}
std::string Emitter::symbol(const SvgContent& svg) {
  auto vb = ViewBox(svg.bounds);
  auto key = vb + "|" + svg.body;
  auto [it, added] = symbols.emplace(key, "");
  if (!added) return it->second;
  auto id = "i" + (options.scopeId.empty() ? std::string{} : options.scopeId + "-") + StableId(key);
  auto body = std::regex_replace(svg.body, std::regex("__ID([0-9]+)__"), id + "-$1");
  sprite += "<symbol" + Attr("id", id) + Attr("viewBox", vb) + " style=\"overflow:visible\">" +
            body + "</symbol>";
  return it->second = id;
}
std::string Emitter::runHTML(const D2CNode& n) {
  std::string out;
  auto& base = n.runs[n.baseRun];
  for (auto& r : n.runs) {
    Style s;
    if (r.size != base.size) s["font-size"] = Pixels(r.size);
    if (r.weight != base.weight) s["font-weight"] = std::to_string(r.weight);
    if (r.spacing != base.spacing) s["letter-spacing"] = Pixels(r.spacing);
    if (r.color != base.color && !r.decoration.count("background")) s["color"] = r.color;
    if (r.family != base.family && !r.family.empty()) {
      auto f = font(r);
      if (!f.empty()) s["font-family"] = f;
    } else if (r.weight != base.weight)
      font(r);
    for (auto& kv : r.decoration)
      if (!base.decoration.count(kv.first) || base.decoration.at(kv.first) != kv.second)
        s[kv.first] = kv.second;
    for (auto& kv : base.decoration)
      if (!r.decoration.count(kv.first)) {
        static const Style resets = {
            {"text-transform", "none"},        {"font-variant", "normal"},
            {"text-decoration", "none"},       {"background", "none"},
            {"background-clip", "border-box"}, {"-webkit-background-clip", "border-box"}};
        auto it = resets.find(kv.first);
        s[kv.first] = kv.first == "color" ? r.color : it == resets.end() ? "initial" : it->second;
      }
    auto txt = HTMLBuilder::EscapeHTML(r.text);
    if (n.wrap) {
      size_t pos = 0;
      while ((pos = txt.find("\xC2\xA0", pos)) != std::string::npos) {
        if (pos && pos + 2 < txt.size() &&
            !std::isspace(static_cast<unsigned char>(txt[pos - 1])) &&
            !std::isspace(static_cast<unsigned char>(txt[pos + 2])))
          txt.replace(pos, 2, " ");
        ++pos;
      }
    }
    out += s.empty() ? txt : "<span" + Attr("class", classFor("hl", s)) + ">" + txt + "</span>";
  }
  return out;
}
void Emitter::emitChildren(const D2CNode& n, std::string& out) {
  bool mixed = std::any_of(n.children.begin(), n.children.end(),
                           [](auto& c) { return !c.flow && !c.staticAnchor; });
  bool hadFlow = false;
  for (auto& c : n.children) {
    bool neg = hadFlow && c.flow && n.layout && !n.layout->wrap && n.layout->gap < 0;
    emit(c, n, mixed && c.flow, neg, out);
    hadFlow |= c.flow;
  }
}
void Emitter::emit(const D2CNode& n, const D2CNode& parent, bool relative, bool negativeGap,
                   std::string& out) {
  auto start = out.size();
  auto url = n.svg ? "" : assets.resolve(n.image);
  bool row = parent.layout && parent.layout->row;
  auto css = nodeStyle(n, row, !url.empty());
  if (negativeGap) css[row ? "margin-left" : "margin-top"] = Pixels(parent.layout->gap);
  if (relative) css.try_emplace("position", "relative");
  std::string name = classFor(n.hint, css), tag = n.tag, attrs;
  if (!n.component.empty()) {
    attrs += Attr("data-comp-id", n.component);
    if (!n.componentName.empty()) attrs += Attr("data-comp-name", n.componentName);
  }
  std::string content;
  switch (n.kind) {
    case Kind::Box:
      if (tag.empty()) tag = "div";
      if (tag == "button") attrs += Attr("type", "button");
      if (options.names) {
        attrs += Attr("data-name", n.name);
        if (origin && n.pageOffset)
          attrs += Attr("data-po", Number(n.pageOffset->x - origin->x) + "," +
                                       Number(n.pageOffset->y - origin->y));
      }
      break;
    case Kind::Text:
      if (tag.empty()) tag = "p";
      content = runHTML(n);
      break;
    case Kind::Input:
      tag = "input";
      attrs += Attr("type", n.email ? "email" : "text") + Attr("placeholder", n.plainText());
      break;
    case Kind::Shape:
      tag = "div";
      break;
    case Kind::Placeholder:
      if (n.svg) {
        tag = "svg";
        attrs += Attr("viewBox", ViewBox({0, 0, n.svg->bounds.width, n.svg->bounds.height})) +
                 Attr("aria-hidden", "true");
        content = "<use" + Attr("href", "#" + symbol(*n.svg)) + "/>";
      } else if (!url.empty()) {
        tag = "img";
        attrs += Attr("src", url) + Attr("alt", n.name);
      } else {
        tag = n.largeImage ? "div" : "i";
        name = std::string("ph ") + (n.largeImage ? "ph-img " : "ph-icon ") + name;
        attrs += Attr("data-ph", n.name);
        if (n.image && !n.image->filePath.empty()) attrs += Attr("data-src", n.image->filePath);
        if (!n.sourceId.empty())
          attrs += Attr("data-node-id", n.sourceId) +
                   Attr("data-export", n.largeImage || n.image ? "png" : "svg");
        else
          report.diagnostics.push_back("placeholder without source id: " + n.name);
        ++report.placeholders;
      }
      break;
  }
  ++report.tags[tag];
  out += "<" + tag + Attr("class", name) + attrs + ">";
  if (n.kind == Kind::Box && !n.children.empty()) {
    out += '\n';
    emitChildren(n, out);
  } else
    out += content;
  if (tag != "input" && tag != "img") out += "</" + tag + ">";
  out += '\n';
  if (options.templates && !n.component.empty() && components[n.component] >= 2 &&
      templated.insert(n.component).second)
    templates += "<template" + Attr("data-comp", n.component) + Attr("data-name", n.name) + ">\n" +
                 out.substr(start) + "</template>\n";
}
std::string Emitter::write(const D2CNode& page, HTMLOutputMode mode) {
  prepare(page);
  bool fragment = mode == HTMLOutputMode::Fragment;
  report.fit = options.fit == HTMLD2CFit::Auto
                   ? (page.box.width <= 750 ? HTMLD2CFit::Rem : HTMLD2CFit::Scale)
                   : options.fit;
  auto root = nodeStyle(page, false, false);
  root.erase("left");
  root.erase("top");
  if (auto it = root.find("height"); it != root.end()) {
    root["min-height"] = it->second;
    root.erase(it);
  }
  root["position"] = "relative";
  root["margin"] = "0 auto";
  root["overflow"] = "hidden";
  std::string body = "<div class=\"page\"";
  if (!page.component.empty())
    body += Attr("data-comp-id", page.component) + Attr("data-comp-name", page.componentName);
  body += ">\n";
  emitChildren(page, body);
  body += "</div>\n";
  if (!dominant.empty())
    for (auto& kv : fonts)
      if (kv.second == dominant) {
        root["font-family"] = "var(--ff-" + kv.first + ")";
        break;
      }
  if (report.fit == HTMLD2CFit::Scale) body = "<div class=\"page-wrap\">\n" + body + "</div>\n";
  if (!sprite.empty())
    body = "<svg class=\"sprite\" aria-hidden=\"true\">" + sprite + "</svg>\n" + body;
  body += templates + FitScript(report.fit, page.box.width, fragment);
  report.cssClasses = rules.size();
  report.svgSymbols = symbols.size();
  report.templates = templated.size();
  if (!fragment)
    return "<!DOCTYPE html>\n<html lang=\"zh-CN\"><head>\n<meta charset=\"utf-8\">\n<meta "
           "name=\"viewport\" content=\"width=device-width,initial-scale=1\">\n<title>" +
           HTMLBuilder::EscapeHTML(page.name) + "</title>\n" + headLinks() + "<style>\n" +
           stylesheet(root, "", page.box.width) + "</style></head>\n<body>\n" + body +
           "</body></html>\n";
  auto id = options.scopeId;
  if (id.empty()) id = "p" + StableId(body + stylesheet(root, "", page.box.width));
  auto selector = "[data-pagx-d2c=\"" + id + "\"]";
  return "<div" + Attr("data-pagx-d2c", id) + ">\n" + headLinks() + "<style>\n" +
         stylesheet(root, selector, page.box.width) + "</style>\n" + body + "</div>\n";
}
}  // namespace pagx::d2c

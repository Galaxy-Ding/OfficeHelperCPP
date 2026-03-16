#include "components/line_coordinates_component.hpp"
#include "elements/line_element.hpp"
#include "utils/zip_archive.hpp"
#include "test_support/headless_assert.hpp"

#include <pugixml.hpp>

#include <cassert>
#include <cmath>
#include <iostream>
#include <string>

using namespace OfficeHelper;

namespace {

bool NearlyEqual(double a, double b, double epsilon = 0.05) {
    return std::abs(a - b) <= epsilon;
}

void TestLineCoordinatesFromNodes() {
    const char* xml = R"xml(
<p:sp xmlns:p="urn:p" xmlns:a="urn:a">
  <p:nvSpPr>
    <p:cNvPr id="5" name="Line 1"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="720000" y="1080000"/>
      <a:ext cx="1440000" cy="360000"/>
    </a:xfrm>
    <a:custGeom>
      <a:pathLst>
        <a:path w="21600" h="21600">
          <a:moveTo><a:pt x="0" y="10800"/></a:moveTo>
          <a:lnTo><a:pt x="21600" y="10800"/></a:lnTo>
        </a:path>
      </a:pathLst>
    </a:custGeom>
    <a:ln w="12700">
      <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
    </a:ln>
  </p:spPr>
</p:sp>
)xml";

    pugi::xml_document doc;
    const pugi::xml_parse_result result = doc.load_string(xml);
    assert(result);

    ZipArchive zip;
    LineCoordinatesComponent coordinates;
    coordinates.ExtractFromShape(doc.child("p:sp"), zip);

    assert(coordinates.HasValidCoordinates());
    assert(coordinates.extractionMethod == "Nodes");
    assert(NearlyEqual(coordinates.startX, 2.0));
    assert(NearlyEqual(coordinates.endX, 6.0));
    assert(NearlyEqual(coordinates.startY, 3.5));
    assert(NearlyEqual(coordinates.endY, 3.5));

    ShapeBounds bounds = coordinates.CalculateBoundsFromCoordinates(0.0);
    assert(bounds.IsValid());
}

void TestLineElementConnectionBinding() {
    const char* xml = R"xml(
<p:cxnSp xmlns:p="urn:p" xmlns:a="urn:a">
  <p:nvCxnSpPr>
    <p:cNvPr id="12" name="Straight Connector 1"/>
    <p:cNvCxnSpPr>
      <a:stCxn id="3" idx="1"/>
      <a:endCxn id="9" idx="2"/>
    </p:cNvCxnSpPr>
    <p:nvPr/>
  </p:nvCxnSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="720000" y="360000"/>
      <a:ext cx="360000" cy="360000"/>
    </a:xfrm>
    <a:prstGeom prst="straightConnector1">
      <a:avLst/>
    </a:prstGeom>
    <a:ln w="12700">
      <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
    </a:ln>
  </p:spPr>
</p:cxnSp>
)xml";

    pugi::xml_document doc;
    const pugi::xml_parse_result result = doc.load_string(xml);
    assert(result);

    ZipArchive zip;
    LineElement element;
    element.InitializeFromShape(doc.child("p:cxnSp"), zip, nullptr, -1);

    const std::string json = element.ToJson();
    assert(json.find("\"type\":\"line\"") != std::string::npos);
    assert(json.find("\"start_shape_id\":\"3\"") != std::string::npos);
    assert(json.find("\"start_index\":1") != std::string::npos);
    assert(json.find("\"end_shape_id\":\"9\"") != std::string::npos);
    assert(json.find("\"end_index\":2") != std::string::npos);
    assert(json.find("\"start_x\":") != std::string::npos);
    assert(json.find("\"end_y\":") != std::string::npos);
}

void TestLineCoordinatesFromBoundsLinePreset() {
    const char* xml = R"xml(
<p:sp xmlns:p="urn:p" xmlns:a="urn:a">
  <p:nvSpPr>
    <p:cNvPr id="42" name="Line Bounds"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="720000" y="720000"/>
      <a:ext cx="2160000" cy="180000"/>
    </a:xfrm>
    <a:prstGeom prst="line">
      <a:avLst/>
    </a:prstGeom>
    <a:ln w="12700">
      <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
    </a:ln>
  </p:spPr>
</p:sp>
)xml";

    pugi::xml_document doc;
    const pugi::xml_parse_result result = doc.load_string(xml);
    assert(result);

    ZipArchive zip;
    LineCoordinatesComponent coordinates;
    coordinates.ExtractFromShape(doc.child("p:sp"), zip);

    assert(coordinates.HasValidCoordinates());
    assert(coordinates.extractionMethod == "Bounds");
    assert(NearlyEqual(coordinates.startX, 2.0));
    assert(NearlyEqual(coordinates.startY, 2.0));
    assert(NearlyEqual(coordinates.endX, 8.0));
    assert(NearlyEqual(coordinates.endY, 2.5));
}

void TestLineCoordinatesFromBoundsWithFlip() {
    const char* xml = R"xml(
<p:sp xmlns:p="urn:p" xmlns:a="urn:a">
  <p:nvSpPr>
    <p:cNvPr id="43" name="Line Bounds Flip"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm flipH="1">
      <a:off x="720000" y="720000"/>
      <a:ext cx="2160000" cy="180000"/>
    </a:xfrm>
    <a:prstGeom prst="line">
      <a:avLst/>
    </a:prstGeom>
    <a:ln w="12700">
      <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
    </a:ln>
  </p:spPr>
</p:sp>
)xml";

    pugi::xml_document doc;
    const pugi::xml_parse_result result = doc.load_string(xml);
    assert(result);

    ZipArchive zip;
    LineCoordinatesComponent coordinates;
    coordinates.ExtractFromShape(doc.child("p:sp"), zip);

    assert(coordinates.HasValidCoordinates());
    assert(coordinates.extractionMethod == "Bounds");
    assert(NearlyEqual(coordinates.startX, 8.0));
    assert(NearlyEqual(coordinates.startY, 2.0));
    assert(NearlyEqual(coordinates.endX, 2.0));
    assert(NearlyEqual(coordinates.endY, 2.5));
}

} // namespace

#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "=== Line Coordinates Tests ===" << std::endl;

    TestLineCoordinatesFromNodes();
    TestLineElementConnectionBinding();
    TestLineCoordinatesFromBoundsLinePreset();
    TestLineCoordinatesFromBoundsWithFlip();

    std::cout << "=== All line coordinate tests passed! ===" << std::endl;
    return 0;
}
#endif

#include "ExCleanupOptions.h"

#include <testing/test_predicates.h>
#include <system/test_tools/test_tools.h>
#include <system/test_tools/compare.h>
#include <system/linq/enumerable.h>
#include <system/func.h>
#include <system/enumerator_adapter.h>
#include <system/console.h>
#include <system/collections/list.h>
#include <system/collections/ienumerable.h>
#include <system/array.h>
#include <iostream>
#include <functional>
#include <drawing/color.h>
#include <cstdint>
#include <Aspose.Words.Cpp/Model/Text/RunCollection.h>
#include <Aspose.Words.Cpp/Model/Text/Run.h>
#include <Aspose.Words.Cpp/Model/Text/ParagraphFormat.h>
#include <Aspose.Words.Cpp/Model/Text/ParagraphCollection.h>
#include <Aspose.Words.Cpp/Model/Text/Paragraph.h>
#include <Aspose.Words.Cpp/Model/Text/ListFormat.h>
#include <Aspose.Words.Cpp/Model/Text/Font.h>
#include <Aspose.Words.Cpp/Model/Styles/StyleType.h>
#include <Aspose.Words.Cpp/Model/Styles/StyleCollection.h>
#include <Aspose.Words.Cpp/Model/Styles/Style.h>
#include <Aspose.Words.Cpp/Model/Sections/Section.h>
#include <Aspose.Words.Cpp/Model/Sections/Body.h>
#include <Aspose.Words.Cpp/Model/Saving/SaveOutputParameters.h>
#include <Aspose.Words.Cpp/Model/Nodes/NodeType.h>
#include <Aspose.Words.Cpp/Model/Nodes/NodeCollection.h>
#include <Aspose.Words.Cpp/Model/Lists/ListCollection.h>
#include <Aspose.Words.Cpp/Model/Lists/List.h>
#include <Aspose.Words.Cpp/Model/Document/DocumentBuilder.h>
#include <Aspose.Words.Cpp/Model/Document/Document.h>
#include <Aspose.Words.Cpp/Model/Document/CleanupOptions.h>

namespace Aspose {

namespace Words {

namespace ApiExamples {

RTTI_INFO_IMPL_HASH(2607401802u, ::Aspose::Words::ApiExamples::ExCleanupOptions, ThisTypeBaseTypesInfo);

namespace gtest_test
{

class ExCleanupOptions : public ::testing::Test
{
protected:
    static System::SharedPtr<::Aspose::Words::ApiExamples::ExCleanupOptions> s_instance;
    
    void SetUp() override
    {
        s_instance->SetUp();
    };
    
    static void SetUpTestCase()
    {
        s_instance = System::MakeObject<::Aspose::Words::ApiExamples::ExCleanupOptions>();
        s_instance->OneTimeSetUp();
    };
    
    static void TearDownTestCase()
    {
        s_instance->OneTimeTearDown();
        s_instance = nullptr;
    };
    
};

System::SharedPtr<::Aspose::Words::ApiExamples::ExCleanupOptions> ExCleanupOptions::s_instance;

} // namespace gtest_test

void ExCleanupOptions::RemoveUnusedResources()
{
    //ExStart
    //ExFor:Document.Cleanup(CleanupOptions)
    //ExFor:CleanupOptions
    //ExFor:CleanupOptions.UnusedLists
    //ExFor:CleanupOptions.UnusedStyles
    //ExFor:CleanupOptions.UnusedBuiltinStyles
    //ExSummary:Shows how to remove all unused custom styles from a document.
    auto doc = System::MakeObject<Aspose::Words::Document>();
    
    doc->get_Styles()->Add(StyleType::List, u"MyListStyle1");
    doc->get_Styles()->Add(StyleType::List, u"MyListStyle2");
    doc->get_Styles()->Add(StyleType::Character, u"MyParagraphStyle1");
    doc->get_Styles()->Add(StyleType::Character, u"MyParagraphStyle2");
    
    // Combined with the built-in styles, the document now has eight styles.
    // A custom style is marked as "used" while there is any text within the document
    // formatted in that style. This means that the 4 styles we added are currently unused.
    ASSERT_EQ(doc->get_Styles()->get_Count(), 8);
    
    // Apply a custom character style, and then a custom list style. Doing so will mark them as "used".
    auto builder = System::MakeObject<Aspose::Words::DocumentBuilder>(doc);
    builder->get_Font()->set_Style(doc->get_Styles()->idx_get(u"MyParagraphStyle1"));
    builder->Writeln(u"Hello world!");
    
    System::SharedPtr<Aspose::Words::Lists::List> list = doc->get_Lists()->Add(doc->get_Styles()->idx_get(u"MyListStyle1"));
    builder->get_ListFormat()->set_List(list);
    builder->Writeln(u"Item 1");
    builder->Writeln(u"Item 2");
    
    // Now, there is one unused character style and one unused list style.
    // The Cleanup() method, when configured with a CleanupOptions object, can target unused styles and remove them.
    auto cleanupOptions = System::MakeObject<Aspose::Words::CleanupOptions>();
    cleanupOptions->set_UnusedLists(true);
    cleanupOptions->set_UnusedStyles(true);
    cleanupOptions->set_UnusedBuiltinStyles(true);
    
    doc->Cleanup(cleanupOptions);
    
    ASSERT_EQ(doc->get_Styles()->get_Count(), 4);
    
    // Removing every node that a custom style is applied to marks it as "unused" again.
    // Rerun the Cleanup method to remove them.
    doc->get_FirstSection()->get_Body()->RemoveAllChildren();
    doc->Cleanup(cleanupOptions);
    
    ASSERT_EQ(doc->get_Styles()->get_Count(), 2);
    //ExEnd
}

namespace gtest_test
{

TEST_F(ExCleanupOptions, RemoveUnusedResources)
{
    s_instance->RemoveUnusedResources();
}

} // namespace gtest_test

void ExCleanupOptions::RemoveDuplicateStyles()
{
    //ExStart
    //ExFor:CleanupOptions.DuplicateStyle
    //ExSummary:Shows how to remove duplicated styles from the document.
    auto doc = System::MakeObject<Aspose::Words::Document>();
    
    // Add two styles to the document with identical properties,
    // but different names. The second style is considered a duplicate of the first.
    System::SharedPtr<Aspose::Words::Style> myStyle = doc->get_Styles()->Add(StyleType::Paragraph, u"MyStyle1");
    myStyle->get_Font()->set_Size(14);
    myStyle->get_Font()->set_Name(u"Courier New");
    myStyle->get_Font()->set_Color(System::Drawing::Color::get_Blue());
    
    System::SharedPtr<Aspose::Words::Style> duplicateStyle = doc->get_Styles()->Add(StyleType::Paragraph, u"MyStyle2");
    duplicateStyle->get_Font()->set_Size(14);
    duplicateStyle->get_Font()->set_Name(u"Courier New");
    duplicateStyle->get_Font()->set_Color(System::Drawing::Color::get_Blue());
    
    ASSERT_EQ(doc->get_Styles()->get_Count(), 6);
    
    // Apply both styles to different paragraphs within the document.
    auto builder = System::MakeObject<Aspose::Words::DocumentBuilder>(doc);
    builder->get_ParagraphFormat()->set_StyleName(myStyle->get_Name());
    builder->Writeln(u"Hello world!");
    
    builder->get_ParagraphFormat()->set_StyleName(duplicateStyle->get_Name());
    builder->Writeln(u"Hello again!");
    
    System::SharedPtr<Aspose::Words::ParagraphCollection> paragraphs = doc->get_FirstSection()->get_Body()->get_Paragraphs();
    
    ASPOSE_ASSERT_EQ(paragraphs->idx_get(0)->get_ParagraphFormat()->get_Style(), myStyle);
    ASPOSE_ASSERT_EQ(paragraphs->idx_get(1)->get_ParagraphFormat()->get_Style(), duplicateStyle);
    
    // Configure a CleanOptions object, then call the Cleanup method to substitute all duplicate styles
    // with the original and remove the duplicates from the document.
    auto cleanupOptions = System::MakeObject<Aspose::Words::CleanupOptions>();
    cleanupOptions->set_DuplicateStyle(true);
    
    doc->Cleanup(cleanupOptions);
    
    ASSERT_EQ(doc->get_Styles()->get_Count(), 5);
    ASPOSE_ASSERT_EQ(paragraphs->idx_get(0)->get_ParagraphFormat()->get_Style(), myStyle);
    ASPOSE_ASSERT_EQ(paragraphs->idx_get(1)->get_ParagraphFormat()->get_Style(), myStyle);
    //ExEnd
}

namespace gtest_test
{

TEST_F(ExCleanupOptions, RemoveDuplicateStyles)
{
    s_instance->RemoveDuplicateStyles();
}

} // namespace gtest_test

void ExCleanupOptions::SymbolicFonts()
{
    //ExStart:SymbolicFonts
    //GistId:39543adaf4446adfab3bf796a5e45276
    //ExFor:CleanupOptions.SymbolicFonts
    //ExSummary:Shows how to replace text formatted with symbolic fonts (Symbol, Wingdings, etc.) with Unicode text.
    auto doc = System::MakeObject<Aspose::Words::Document>(System::String(get_MyDir() + u"Rendering.docx"));
    
    // Symbolic fonts display characters with glyphs of their own. For example, the "Symbol" font
    // displays the U+F057 character as "Ω", so the text loses its meaning without the font.
    System::ArrayPtr<System::String> symbolicFonts = System::MakeArray<System::String>({u"Symbol", u"Wingdings"});
    auto Describe = [](System::SharedPtr<Aspose::Words::Run> run) -> System::String
    {
        return System::String::Format(u"\"{0}\" ({1}), font \"{2}\"", run->get_Text(), System::String::Join(u" ", run->get_Text().ToCharArray()->LINQ_Select(static_cast<System::Func<char16_t, System::String>>(static_cast<std::function<System::String(char16_t c)>>([](char16_t c) -> System::String
        {
            return System::String::Format(u"U+{0:X4}", (int32_t)c);
        })))), run->get_Font()->get_Name());
    };
    
    auto paragraphs = System::MakeObject<System::Collections::Generic::List<System::SharedPtr<Aspose::Words::Paragraph>>>();
    for (auto&& run : System::IterateOver<Aspose::Words::Run>(doc->GetChildNodes(NodeType::Run, true)))
    {
        if (!symbolicFonts->LINQ_Contains(run->get_Font()->get_Name()))
        {
            continue;
        }
        
        std::cout << System::String::Format(u"Before: {0}", Describe(run)) << std::endl;
        if (!paragraphs->Contains(run->get_ParentParagraph()))
        {
            paragraphs->Add(run->get_ParentParagraph());
        }
    }
    
    // Replace the symbolic text with the equivalent Unicode text formatted with appropriate Unicode fonts.
    auto cleanupOptions = System::MakeObject<Aspose::Words::CleanupOptions>();
    cleanupOptions->set_SymbolicFonts(true);
    doc->Cleanup(cleanupOptions);
    
    // The same paragraphs now show the symbols as regular Unicode characters, for example, "Ω" is U+03A9.
    for (auto&& paragraph : paragraphs)
    {
        for (auto&& run : System::IterateOver<Aspose::Words::Run>(paragraph->get_Runs()))
        {
            if (run->get_Text().ToCharArray()->LINQ_Any(static_cast<System::Func<char16_t, bool>>(static_cast<std::function<bool(char16_t c)>>([](char16_t c) -> bool
            {
                return c > 0x7F;
            }))))
            {
                std::cout << System::String::Format(u"After: {0}", Describe(run)) << std::endl;
            }
        }
    }
    
    doc->Save(get_ArtifactsDir() + u"CleanupOptions.SymbolicFonts.docx");
    //ExEnd:SymbolicFonts
    
    ASSERT_GT(paragraphs->get_Count(), 0);
    ASSERT_FALSE(doc->GetChildNodes(NodeType::Run, true)->LINQ_Cast<System::SharedPtr<Aspose::Words::Run>>()->LINQ_Any(static_cast<System::Func<System::SharedPtr<Aspose::Words::Run>, bool>>(static_cast<std::function<bool(System::SharedPtr<Aspose::Words::Run> r)>>([&symbolicFonts](System::SharedPtr<Aspose::Words::Run> r) -> bool
    {
        return symbolicFonts->LINQ_Contains(r->get_Font()->get_Name());
    }))));
}

namespace gtest_test
{

TEST_F(ExCleanupOptions, SymbolicFonts)
{
    s_instance->SymbolicFonts();
}

} // namespace gtest_test

} // namespace ApiExamples
} // namespace Words
} // namespace Aspose

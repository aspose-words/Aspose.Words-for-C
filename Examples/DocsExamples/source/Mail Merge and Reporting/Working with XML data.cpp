#include "Working with XML data.h"

namespace DocsExamples { namespace Mail_Merge_and_Reporting { namespace gtest_test {

class WorkingWithXmlData : public ::testing::Test
{
protected:
    static void SetUpTestCase()
    {
        ::DocsExamples::DocsExamplesBase::OneTimeSetUp();
    }

    static void TearDownTestCase()
    {
        ::DocsExamples::DocsExamplesBase::OneTimeTearDown();
    }
};

TEST_F(WorkingWithXmlData, XmlMailMerge)
{
    System::MakeObject<::DocsExamples::Mail_Merge_and_Reporting::WorkingWithXmlData>()->XmlMailMerge();
}

}}} // namespace DocsExamples::Mail_Merge_and_Reporting::gtest_test

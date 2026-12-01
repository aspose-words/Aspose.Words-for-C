#include "Nested MailMerge custom.h"

namespace DocsExamples { namespace Mail_Merge_and_Reporting { namespace Custom_examples { namespace gtest_test {

class NestedMailMergeCustom : public ::testing::Test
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

TEST_F(NestedMailMergeCustom, CustomMailMerge)
{
    MakeObject<::DocsExamples::Mail_Merge_and_Reporting::Custom_examples::NestedMailMergeCustom>()->CustomMailMerge();
}

TEST_F(NestedMailMergeCustom, NestedMailMerge)
{
    MakeObject<::DocsExamples::Mail_Merge_and_Reporting::Custom_examples::NestedMailMergeCustom>()->NestedMailMerge();
}

}}}} // namespace DocsExamples::Mail_Merge_and_Reporting::Custom_examples::gtest_test

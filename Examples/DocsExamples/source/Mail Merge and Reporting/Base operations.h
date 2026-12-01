#pragma once

#include <cstddef>
#include <cstdint>
#include <vector>
#include <Aspose.Words.Cpp/Document.h>
#include <Aspose.Words.Cpp/DocumentBuilder.h>
#include <Aspose.Words.Cpp/Fields/Field.h>
#include <Aspose.Words.Cpp/Fields/FieldMergeField.h>
#include <Aspose.Words.Cpp/MailMerging/IMailMergeDataSource.h>
#include <Aspose.Words.Cpp/MailMerging/MailMerge.h>
#include <Aspose.Words.Cpp/MailMerging/MailMergeRegionInfo.h>
#include <Aspose.Words.Cpp/NodeCollection.h>
#include <Aspose.Words.Cpp/Paragraph.h>
#include <Aspose.Words.Cpp/SaveFormat.h>
#include <Aspose.Words.Cpp/Saving/SaveOutputParameters.h>
#include <system/array.h>
#include <system/collections/ilist.h>
#include <system/enumerator_adapter.h>
#include <system/object_ext.h>
#include <system/test_tools/compare.h>
#include <system/test_tools/test_tools.h>
#include <testing/test_predicates.h>
#include <SQLiteCpp.h>

#include "DocsExamplesBase.h"

using System::ArrayPtr;
using System::MakeArray;
using System::MakeObject;
using System::SharedPtr;
using System::String;

using namespace Aspose::Words;
using namespace Aspose::Words::MailMerging;

namespace DocsExamples { namespace Mail_Merge_and_Reporting {

class BaseOperations : public DocsExamplesBase
{
public:
    void SimpleMailMerge()
    {
        //ExStart:ExecuteSimpleMailMerge
        //GistId:533914df569fd0a1003bec94eff1d505
        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);
        
        builder->InsertField(u" MERGEFIELD CustomerName ");
        builder->InsertParagraph();
        builder->InsertField(u" MERGEFIELD Item ");
        builder->InsertParagraph();
        builder->InsertField(u" MERGEFIELD Quantity ");

        auto boxHelper = [](const char16_t* value) { return System::ObjectExt::Box<String>(value); };

        // Fill the fields in the document with user data.
        doc->get_MailMerge()->Execute(
            MakeArray<String>({u"CustomerName", u"Item", u"Quantity"}),
            MakeArray<SharedPtr<System::Object>>(
                { boxHelper(u"John Doe"), boxHelper(u"Hawaiian"), boxHelper(u"2")}));

        doc->Save(ArtifactsDir + u"BaseOperations.SimpleMailMerge.docx");
        //ExEnd:ExecuteSimpleMailMerge
    }

    void MailMergeWithRegions()
    {
        //ExStart:MailMergeWithRegions
        //GistId:533914df569fd0a1003bec94eff1d505
        struct Order
        {
            String itemName;
            int32_t quantity;
        };

        struct Customer
        {
            String name;
            std::vector<Order> orders;
        };

        class OrderDataSource : public IMailMergeDataSource
        {
        public:
            explicit OrderDataSource(const std::vector<Order>& orders) : orders_(orders) {}

            String get_TableName() override { return u"Orders"; }

            bool MoveNext() override
            {
                if (next_ == orders_.size())
                    return false;

                ++next_;
                return true;
            }

            bool GetValue(String fieldName, SharedPtr<System::Object>& fieldValue) override
            {
                const auto& order = orders_[next_ - 1];
                if (fieldName == u"ItemName")
                    fieldValue = System::ObjectExt::Box<String>(order.itemName);
                else if (fieldName == u"Quantity")
                    fieldValue = System::ObjectExt::Box<int32_t>(order.quantity);
                else
                {
                    fieldValue.reset();
                    return false;
                }

                return true;
            }

            SharedPtr<IMailMergeDataSource> GetChildDataSource(String) override { return nullptr; }

        private:
            std::vector<Order> orders_;
            std::size_t next_ = 0;
        };

        class CustomerDataSource : public IMailMergeDataSource
        {
        public:
            explicit CustomerDataSource(const std::vector<Customer>& customers) : customers_(customers) {}

            String get_TableName() override { return u"Customers"; }

            bool MoveNext() override
            {
                if (next_ == customers_.size())
                    return false;

                ++next_;
                return true;
            }

            bool GetValue(String fieldName, SharedPtr<System::Object>& fieldValue) override
            {
                if (fieldName != u"CustomerName")
                {
                    fieldValue.reset();
                    return false;
                }

                fieldValue = System::ObjectExt::Box<String>(customers_[next_ - 1].name);
                return true;
            }

            SharedPtr<IMailMergeDataSource> GetChildDataSource(String tableName) override
            {
                if (tableName == u"Orders")
                    return MakeObject<OrderDataSource>(customers_[next_ - 1].orders);

                return nullptr;
            }

        private:
            std::vector<Customer> customers_;
            std::size_t next_ = 0;
        };

        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);

        builder->InsertField(u"MERGEFIELD TableStart:Customers");
        builder->Write(u"Orders for ");
        builder->InsertField(u"MERGEFIELD CustomerName");
        builder->Write(u":");

        builder->StartTable();
        builder->InsertCell();
        builder->Write(u"Item");
        builder->InsertCell();
        builder->Write(u"Quantity");
        builder->EndRow();

        builder->InsertCell();
        builder->InsertField(u"MERGEFIELD TableStart:Orders");
        builder->InsertField(u"MERGEFIELD ItemName");
        builder->InsertCell();
        builder->InsertField(u"MERGEFIELD Quantity");
        builder->InsertField(u"MERGEFIELD TableEnd:Orders");
        builder->EndTable();

        builder->InsertField(u"MERGEFIELD TableEnd:Customers");

        const std::vector<Customer> customers{
            {u"John Doe", {{u"Hawaiian", 2}}},
            {u"Jane Doe", {{u"Pepperoni", 1}, {u"Chicago", 1}}},
        };
        doc->get_MailMerge()->ExecuteWithRegions(MakeObject<CustomerDataSource>(customers));
        doc->Save(ArtifactsDir + u"BaseOperations.MailMergeWithRegions.docx");
        //ExEnd:MailMergeWithRegions

        auto saved = MakeObject<Document>(ArtifactsDir + u"BaseOperations.MailMergeWithRegions.docx");
        auto tables = saved->GetChildNodes(NodeType::Table, true);
        ASSERT_EQ(2, tables->get_Count());
        const auto text = saved->GetText();
        const auto john = text.IndexOf(u"Orders for John Doe:");
        const auto hawaiian = text.IndexOf(u"Hawaiian\a2");
        const auto jane = text.IndexOf(u"Orders for Jane Doe:");
        const auto pepperoni = text.IndexOf(u"Pepperoni\a1");
        const auto chicago = text.IndexOf(u"Chicago\a1");
        ASSERT_GE(john, 0);
        EXPECT_GT(hawaiian, john);
        EXPECT_GT(jane, hawaiian);
        EXPECT_GT(pepperoni, jane);
        EXPECT_GT(chicago, pepperoni);
        EXPECT_EQ(0, saved->get_MailMerge()->GetFieldNames()->get_Length());
    }


    void ProduceMultipleDocuments()
    {
        //ExStart:ProduceMultipleDocuments
        //GistId:533914df569fd0a1003bec94eff1d505
        auto sourceTemplate = MakeObject<Document>(MyDir + u"Mail merge destination - Northwind suppliers.docx");
        // Remove the region boundaries once to use the template for single-record merges.
        auto region = sourceTemplate->get_MailMerge()->GetRegionsByName(u"Suppliers")->idx_get(0);
        region->get_EndField()->Remove();
        region->get_StartField()->Remove();

        SQLite::Database database((DatabaseDir + u"Northwind.db").ToUtf8String(), SQLite::OPEN_READONLY);
        SQLite::Statement rows(database, "SELECT * FROM Suppliers ORDER BY SupplierID");
        const int columnCount = rows.getColumnCount();
        auto fields = MakeArray<String>(columnCount);
        auto values = MakeArray<SharedPtr<System::Object>>(columnCount);
        for (int i = 0; i < columnCount; ++i)
            fields[i] = String::FromUtf8(rows.getColumnName(i));

        int counter = 1;
        while (rows.executeStep())
        {
            for (int i = 0; i < columnCount; ++i)
                values[i] = System::ObjectExt::Box<String>(String::FromUtf8(rows.getColumn(i).getText()));

            auto document = sourceTemplate->Clone();
            document->get_MailMerge()->Execute(fields, values);
            document->Save(ArtifactsDir + String::Format(u"BaseOperations.ProduceMultipleDocuments_{0}.docx", counter++));
        }
        //ExEnd:ProduceMultipleDocuments

        ASSERT_EQ(29, counter - 1);
    }

    void UseIfElseMustache()
    {
        //ExStart:UseIfElseMustache
        //GistId:c1bbd76f39074502f828f4ae24ee3681
        auto doc = MakeObject<Document>(MyDir + u"Mail merge destinations - Mustache syntax.docx");

        doc->get_MailMerge()->set_UseNonMergeFields(true);
        doc->get_MailMerge()->Execute(MakeArray<String>({u"GENDER"}), MakeArray<SharedPtr<System::Object>>({System::ObjectExt::Box<String>(u"MALE")}));

        doc->Save(ArtifactsDir + u"BaseOperations.IfElseMustache.docx");
        //ExEnd:UseIfElseMustache
    }

    void GetRegionsByName()
    {
        //ExStart:GetRegionsByName
        //GistId:5c23f9f9a360347715de2a3123b0604f
        auto doc = MakeObject<Document>(MyDir + u"Mail merge regions.docx");

        //ExStart:GetRegionsHierarchy
        //GistId:5c23f9f9a360347715de2a3123b0604f
        SharedPtr<MailMergeRegionInfo> regionInfo = doc->get_MailMerge()->GetRegionsHierarchy();
        //ExEnd:GetRegionsHierarchy

        SharedPtr<System::Collections::Generic::IList<SharedPtr<MailMergeRegionInfo>>> regions = doc->get_MailMerge()->GetRegionsByName(u"Region1");
        ASSERT_EQ(1, doc->get_MailMerge()->GetRegionsByName(u"Region1")->get_Count());
        for (const auto& region : System::IterateOver(regions))
        {
            ASSERT_EQ(u"Region1", region->get_Name());
        }

        regions = doc->get_MailMerge()->GetRegionsByName(u"Region2");
        ASSERT_EQ(1, doc->get_MailMerge()->GetRegionsByName(u"Region2")->get_Count());
        for (const auto& region : System::IterateOver(regions))
        {
            ASSERT_EQ(u"Region2", region->get_Name());
        }

        regions = doc->get_MailMerge()->GetRegionsByName(u"NestedRegion1");
        ASSERT_EQ(2, doc->get_MailMerge()->GetRegionsByName(u"NestedRegion1")->get_Count());
        for (const auto& region : System::IterateOver(regions))
        {
            ASSERT_EQ(u"NestedRegion1", region->get_Name());
        }
        //ExEnd:GetRegionsByName
    }

    void MustacheGreeting()
    {
        //ExStart:MustacheGreeting
        //GistId:c1bbd76f39074502f828f4ae24ee3681
        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);
        builder->Write(u"Dear {{FirstName}},");

        auto mailMerge = doc->get_MailMerge();
        mailMerge->set_UseNonMergeFields(true);
        mailMerge->Execute(MakeArray<String>({ u"FirstName" }),
            MakeArray<SharedPtr<System::Object>>({ System::ObjectExt::Box<String>(u"Ada") }));
        doc->Save(ArtifactsDir + u"BaseOperations.MustacheGreeting.docx");
        //ExEnd:MustacheGreeting

        ASSERT_TRUE(doc->GetText().Contains(u"Dear Ada,"));
        ASSERT_FALSE(doc->GetText().Contains(u"{{FirstName}}"));
    }

    void MustacheSyntaxUsingDataTable()
    {
        //ExStart:MustacheSyntaxUsingDataTable
        //GistId:c1bbd76f39074502f828f4ae24ee3681
        class NumberDataSource : public IMailMergeDataSource
        {
        public:
            String get_TableName() override { return u"list"; }

            bool MoveNext() override
            {
                if (next_ == numbers_.size())
                    return false;
                ++next_;
                return true;
            }

            bool GetValue(String fieldName, SharedPtr<System::Object>& fieldValue) override
            {
                if (fieldName == u"Number")
                {
                    fieldValue = System::ObjectExt::Box<String>(numbers_[next_ - 1]);
                    return true;
                }
                fieldValue.reset();
                return false;
            }

            SharedPtr<IMailMergeDataSource> GetChildDataSource(String) override
            {
                return nullptr;
            }

        private:
            const std::vector<String> numbers_{ u"1", u"2" };
            std::size_t next_ = 0;
        };

        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);
        builder->Writeln(u"{{#foreach list}}");
        builder->Writeln(u"Number {{Number}}");
        builder->Writeln(u"{{/foreach list}}");

        auto mailMerge = doc->get_MailMerge();
        mailMerge->set_UseNonMergeFields(true);
        mailMerge->ExecuteWithRegions(MakeObject<NumberDataSource>());
        doc->Save(ArtifactsDir + u"BaseOperations.MustacheSyntaxUsingDataTable.docx");
        //ExEnd:MustacheSyntaxUsingDataTable

        auto text = doc->GetText();
        auto first = text.IndexOf(u"Number 1");
        ASSERT_GE(first, 0);
        ASSERT_GT(text.IndexOf(u"Number 2"), first);
        ASSERT_FALSE(text.Contains(u"{{"));
    }

};

}} // namespace DocsExamples::Mail_Merge_and_Reporting

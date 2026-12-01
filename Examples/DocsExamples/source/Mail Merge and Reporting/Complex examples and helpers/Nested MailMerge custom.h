#pragma once

#include <Aspose.Words.Cpp/Document.h>
#include <Aspose.Words.Cpp/DocumentBuilder.h>
#include <Aspose.Words.Cpp/MailMerging/IMailMergeDataSource.h>
#include <Aspose.Words.Cpp/MailMerging/MailMerge.h>
#include <Aspose.Words.Cpp/Saving/SaveOutputParameters.h>
#include <system/array.h>
#include <system/object_ext.h>
#include <xml/xml_document.h>
#include <xml/xml_element.h>
#include <xml/xml_node_list.h>
#include <xml/xml_reader.h>
#include <cstddef>
#include <cstdint>
#include <utility>
#include <vector>

#include "DocsExamplesBase.h"

namespace DocsExamples { namespace Mail_Merge_and_Reporting { namespace Custom_examples {

using Aspose::Words::Document;
using Aspose::Words::DocumentBuilder;
using Aspose::Words::MailMerging::IMailMergeDataSource;
using System::MakeObject;
using System::Object;
using System::ObjectExt;
using System::SharedPtr;
using System::String;

class NestedMailMergeCustom : public DocsExamplesBase
{
public:
    void NestedMailMerge()
    {
        //ExStart:NestedMailMerge
        //GistId:e9d8b1e8e08b2e0d550c17b18b937499
        class InvoiceDataSource : public IMailMergeDataSource
        {
        public:
            InvoiceDataSource(String tableName, SharedPtr<System::Xml::XmlNodeList> records)
                : tableName_(tableName), records_(records)
            {
            }

            String get_TableName() override { return tableName_; }

            bool MoveNext() override
            {
                if (next_ == records_->get_Count())
                    return false;

                current_ = records_->idx_get(next_++);
                return true;
            }

            bool GetValue(String fieldName, SharedPtr<Object>& fieldValue) override
            {
                auto value = current_->idx_get(fieldName);
                if (!value)
                {
                    fieldValue.reset();
                    return false;
                }

                fieldValue = ObjectExt::Box<String>(value->get_InnerText());
                return true;
            }

            //ExStart:GetOrderItems
            //GistId:e9d8b1e8e08b2e0d550c17b18b937499
            SharedPtr<IMailMergeDataSource> GetChildDataSource(String tableName) override
            {
                if (tableName_ == u"Order" && tableName == u"Item")
                    return MakeObject<InvoiceDataSource>(tableName, current_->SelectNodes(u"Item"));

                return nullptr;
            }
            //ExEnd:GetOrderItems

        private:
            String tableName_;
            SharedPtr<System::Xml::XmlNodeList> records_;
            SharedPtr<System::Xml::XmlNode> current_;
            int next_ = 0;
        };

        auto xml = MakeObject<System::Xml::XmlDocument>();
        xml->Load(System::Xml::XmlReader::Create(MyDir + u"Mail merge data - Orders.xml"));

        auto doc = MakeObject<Document>(MyDir + u"Mail merge destinations - Invoice.docx");
        auto orders = MakeObject<InvoiceDataSource>(u"Order", xml->SelectNodes(u"/Orders/Order"));
        doc->get_MailMerge()->ExecuteWithRegions(orders);
        doc->Save(ArtifactsDir + u"NestedMailMergeCustom.NestedMailMerge.docx");
        //ExEnd:NestedMailMerge

        const auto text = doc->GetText();
        const auto firstOrder = text.IndexOf(u"Nelson Street");
        const auto firstItem = text.IndexOf(u"BBQ Chicken Pizza");
        const auto secondItem = text.IndexOf(u"1.5 Litre Coke");
        const auto secondOrder = text.IndexOf(u"Parkville Avenue");
        const auto thirdItem = text.IndexOf(u"Hawaiian Pizza");
        const auto fourthItem = text.IndexOf(u"Fries");
        ASSERT_GE(firstOrder, 0);
        EXPECT_GT(firstItem, firstOrder);
        EXPECT_GT(secondItem, firstItem);
        EXPECT_GT(secondOrder, secondItem);
        EXPECT_GT(thirdItem, secondOrder);
        EXPECT_GT(fourthItem, thirdItem);
        EXPECT_EQ(0, doc->get_MailMerge()->GetFieldNames()->get_Length());
    }

    void CustomMailMerge()
    {
        //ExStart:NestedMailMergeCustom
        struct Order
        {
            String name;
            int32_t quantity;
        };

        struct Customer
        {
            String fullName;
            String address;
            std::vector<Order> orders;
        };

        class OrderMailMergeDataSource : public IMailMergeDataSource
        {
        public:
            explicit OrderMailMergeDataSource(const std::vector<Order>& orders) : orders_(orders) {}
            String get_TableName() override { return u"Order"; }
            bool MoveNext() override
            {
                if (next_ == orders_.size())
                    return false;
                ++next_;
                return true;
            }
            bool GetValue(String fieldName, SharedPtr<Object>& fieldValue) override
            {
                const auto& order = orders_[next_ - 1];
                if (fieldName == u"Name")
                {
                    fieldValue = ObjectExt::Box<String>(order.name);
                    return true;
                }
                if (fieldName == u"Quantity")
                {
                    fieldValue = ObjectExt::Box<int32_t>(order.quantity);
                    return true;
                }
                fieldValue.reset();
                return false;
            }
            SharedPtr<IMailMergeDataSource> GetChildDataSource(String) override { return nullptr; }

        private:
            std::vector<Order> orders_;
            std::size_t next_ = 0;
        };

        class CustomerMailMergeDataSource : public IMailMergeDataSource
        {
        public:
            explicit CustomerMailMergeDataSource(std::vector<Customer> customers) : customers_(std::move(customers)) {}
            String get_TableName() override { return u"Customer"; }
            bool MoveNext() override
            {
                if (next_ == customers_.size())
                    return false;
                ++next_;
                return true;
            }
            bool GetValue(String fieldName, SharedPtr<Object>& fieldValue) override
            {
                const auto& customer = customers_[next_ - 1];
                if (fieldName == u"FullName")
                {
                    fieldValue = ObjectExt::Box<String>(customer.fullName);
                    return true;
                }
                if (fieldName == u"Address")
                {
                    fieldValue = ObjectExt::Box<String>(customer.address);
                    return true;
                }
                fieldValue.reset();
                return false;
            }
            //ExStart:GetChildDataSource
            //GistId:e9d8b1e8e08b2e0d550c17b18b937499
            SharedPtr<IMailMergeDataSource> GetChildDataSource(String tableName) override
            {
                if (tableName == u"Order")
                    return MakeObject<OrderMailMergeDataSource>(customers_[next_ - 1].orders);
                return nullptr;
            }
            //ExEnd:GetChildDataSource

        private:
            std::vector<Customer> customers_;
            std::size_t next_ = 0;
        };

        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);
        builder->InsertField(u" MERGEFIELD TableStart:Customer");
        builder->Write(u"Full name:\t");
        builder->InsertField(u" MERGEFIELD FullName ");
        builder->Write(u"\nAddress:\t");
        builder->InsertField(u" MERGEFIELD Address ");
        builder->Write(u"\nOrders:\n");
        builder->InsertField(u" MERGEFIELD TableStart:Order");
        builder->Write(u"\tItem name:\t");
        builder->InsertField(u" MERGEFIELD Name ");
        builder->Write(u"\n\tQuantity:\t");
        builder->InsertField(u" MERGEFIELD Quantity ");
        builder->InsertParagraph();
        builder->InsertField(u" MERGEFIELD TableEnd:Order");
        builder->InsertField(u" MERGEFIELD TableEnd:Customer");

        std::vector<Customer> customers{
            {u"Thomas Hardy", u"120 Hanover Sq., London", {{u"Rugby World Cup Cap", 2}, {u"Rugby World Cup Ball", 1}}},
            {u"Paolo Accorti", u"Via Monte Bianco 34, Torino", {{u"Rugby World Cup Guide", 1}}},
        };
        doc->get_MailMerge()->ExecuteWithRegions(MakeObject<CustomerMailMergeDataSource>(std::move(customers)));
        doc->Save(ArtifactsDir + u"NestedMailMergeCustom.CustomMailMerge.docx");
        //ExEnd:NestedMailMergeCustom

        const auto text = doc->GetText();
        const auto thomas = text.IndexOf(u"Thomas Hardy");
        const auto cap = text.IndexOf(u"Rugby World Cup Cap");
        const auto ball = text.IndexOf(u"Rugby World Cup Ball");
        const auto paolo = text.IndexOf(u"Paolo Accorti");
        const auto guide = text.IndexOf(u"Rugby World Cup Guide");
        ASSERT_GE(thomas, 0);
        ASSERT_GT(cap, thomas);
        ASSERT_GT(ball, cap);
        ASSERT_GT(paolo, ball);
        ASSERT_GT(guide, paolo);
        EXPECT_TRUE(text.Substring(cap, ball - cap).Contains(u"Quantity:\t2"));
        EXPECT_TRUE(text.Substring(ball, paolo - ball).Contains(u"Quantity:\t1"));
        EXPECT_TRUE(text.Substring(guide).Contains(u"Quantity:\t1"));
    }
};

}}} // namespace DocsExamples::Mail_Merge_and_Reporting::Custom_examples

#pragma once

#include <cstdint>
#include <Aspose.Words.Cpp/Document.h>
#include <Aspose.Words.Cpp/DocumentBuilder.h>
#include <Aspose.Words.Cpp/Drawing/ImageData.h>
#include <Aspose.Words.Cpp/Drawing/Shape.h>
#include <Aspose.Words.Cpp/Drawing/ShapeType.h>
#include <Aspose.Words.Cpp/Drawing/WrapType.h>
#include <Aspose.Words.Cpp/Fields/FieldMergeField.h>
#include <Aspose.Words.Cpp/Fields/FieldNextIf.h>
#include <Aspose.Words.Cpp/Fields/FieldSkipIf.h>
#include <Aspose.Words.Cpp/Fields/FieldType.h>
#include <Aspose.Words.Cpp/Fields/FormField.h>
#include <Aspose.Words.Cpp/Fields/MergeFieldImageDimension.h>
#include <Aspose.Words.Cpp/Fields/MergeFieldImageDimensionUnit.h>
#include <Aspose.Words.Cpp/Fields/TextFormFieldType.h>
#include <Aspose.Words.Cpp/MailMerging/FieldMergingArgs.h>
#include <Aspose.Words.Cpp/MailMerging/IFieldMergingCallback.h>
#include <Aspose.Words.Cpp/MailMerging/IMailMergeDataSource.h>
#include <Aspose.Words.Cpp/MailMerging/IMailMergeDataSourceRoot.h>
#include <Aspose.Words.Cpp/MailMerging/ImageFieldMergingArgs.h>
#include <Aspose.Words.Cpp/MailMerging/MailMerge.h>
#include <Aspose.Words.Cpp/MailMerging/MailMergeCleanupOptions.h>
#include <Aspose.Words.Cpp/Saving/SaveOutputParameters.h>
#include <Aspose.Words.Cpp/NodeCollection.h>
#include <Aspose.Words.Cpp/Section.h>
#include <Aspose.Words.Cpp/Body.h>
#include <system/array.h>
#include <system/enum_helpers.h>
#include <system/object_ext.h>
#include <system/io/memory_stream.h>
#include <SQLiteCpp.h>

#include "DocsExamplesBase.h"

using System::ArrayPtr;
using System::MakeArray;
using System::MakeObject;
using System::SharedPtr;
using System::String;

using namespace Aspose::Words;
using namespace Aspose::Words::Drawing;
using namespace Aspose::Words::Fields;
using namespace Aspose::Words::MailMerging;

namespace DocsExamples { namespace Mail_Merge_and_Reporting {

class WorkingWithFields_ : public DocsExamplesBase
{
public:
    void MailMergeFormFields()
    {
        //ExStart:MailMergeFormFields
        //GistId:ddccf77b5913aa75ccc9ddbc0b9b0937
        auto doc = MakeObject<Document>(MyDir + u"Mail merge destinations - Fax.docx");

        // Setup mail merge event handler to do the custom work.
        doc->get_MailMerge()->set_FieldMergingCallback(MakeObject<WorkingWithFields_::HandleMergeField>());
        // Trim trailing and leading whitespaces mail merge values.
        doc->get_MailMerge()->set_TrimWhitespaces(false);

        ArrayPtr<String> fieldNames =
            MakeArray<String>({u"RecipientName", u"SenderName", u"FaxNumber", u"PhoneNumber", u"Subject", u"Body", u"Urgent", u"ForReview", u"PleaseComment"});

        ArrayPtr<SharedPtr<System::Object>> fieldValues = MakeArray<SharedPtr<System::Object>>(
            {System::ObjectExt::Box<String>(u"Josh"), System::ObjectExt::Box<String>(u"Jenny"), System::ObjectExt::Box<String>(u"123456789"),
             System::ObjectExt::Box<String>(u""), System::ObjectExt::Box<String>(u"Hello"), System::ObjectExt::Box<String>(u"<b>HTML Body Test message 1</b>"),
             System::ObjectExt::Box<bool>(true), System::ObjectExt::Box<bool>(false), System::ObjectExt::Box<bool>(true)});

        doc->get_MailMerge()->Execute(fieldNames, fieldValues);

        doc->Save(ArtifactsDir + u"WorkingWithFields.MailMergeFormFields.docx");
        //ExEnd:MailMergeFormFields
    }

    void FieldNext()
    {
        //ExStart:FieldNext
        //GistId:5c23f9f9a360347715de2a3123b0604f
        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);

        // Use NextIf field. A NEXTIF field has the same function as a NEXT field,
        // but it skips to the next row only if a statement constructed by the following 3 properties is true.
        auto fieldNextIf = System::ExplicitCast<FieldNextIf>(builder->InsertField(FieldType::FieldNextIf, true));

        // Or use SkipIf field.
        auto fieldSkipIf = System::ExplicitCast<FieldSkipIf>(builder->InsertField(FieldType::FieldSkipIf, true));

        fieldNextIf->set_LeftExpression(u"5");
        fieldNextIf->set_RightExpression(u"2 + 3");
        fieldNextIf->set_ComparisonOperator(u"=");

        doc->Save(ArtifactsDir + u"WorkingWithFields.FieldNext.docx");
        //ExEnd:FieldNext
    }

    //ExStart:HandleMergeField
    //GistId:e6cbe9c284f1ab7f49d25fe24a7de4dd
    class HandleMergeField : public IFieldMergingCallback
    {
    private:
        SharedPtr<DocumentBuilder> mBuilder;

        /// <summary>
        /// This handler is called for every mail merge field found in the document,
        /// for every record found in the data source.
        /// </summary>
        void FieldMerging(SharedPtr<FieldMergingArgs> e) override
        {
            if (mBuilder == nullptr)
            {
                mBuilder = MakeObject<DocumentBuilder>(e->get_Document());
            }

            // We decided that we want all boolean values to be output as check box form fields.
            if (System::ObjectExt::Is<bool>(e->get_FieldValue()))
            {
                // Move the "cursor" to the current merge field.
                mBuilder->MoveToMergeField(e->get_FieldName());

                String checkBoxName = String::Format(u"{0}{1}", e->get_FieldName(), e->get_RecordIndex());

                mBuilder->InsertCheckBox(checkBoxName, System::ObjectExt::Unbox<bool>(e->get_FieldValue()), 0);

                return;
            }

            if (e->get_FieldName() == u"Body")
            {
                mBuilder->MoveToMergeField(e->get_FieldName());
                mBuilder->InsertHtml(System::ObjectExt::Unbox<String>(e->get_FieldValue()));
            }
            else if (e->get_FieldName() == u"Subject")
            {
                mBuilder->MoveToMergeField(e->get_FieldName());
                String textInputName = String::Format(u"{0}{1}", e->get_FieldName(), e->get_RecordIndex());
                mBuilder->InsertTextInput(textInputName, TextFormFieldType::Regular, u"", System::ObjectExt::Unbox<String>(e->get_FieldValue()), 0);
            }
        }

        //ExStart:ImageFieldMerging
        //GistId:ddccf77b5913aa75ccc9ddbc0b9b0937
        void ImageFieldMerging(SharedPtr<ImageFieldMergingArgs> args) override
        {
            args->set_ImageFileName(ImagesDir + u"Barcode.png");
            args->get_ImageWidth()->set_Value(200);
            args->set_ImageHeight(MakeObject<MergeFieldImageDimension>(200, MergeFieldImageDimensionUnit::Percent));
        }
        //ExEnd:ImageFieldMerging
    };
    //ExEnd:HandleMergeField

    void MailMergeImageFromBlob()
    {
        //ExStart:MailMergeImageFromBlob
        //GistId:533914df569fd0a1003bec94eff1d505
        class EmployeeDataSource : public IMailMergeDataSource
        {
        public:
            explicit EmployeeDataSource(SQLite::Statement& rows) : rows_(rows) {}

            String get_TableName() override { return u"Employees"; }
            bool MoveNext() override { return rows_.executeStep(); }

            bool GetValue(String fieldName, SharedPtr<System::Object>& fieldValue) override
            {
                for (int i = 0; i < rows_.getColumnCount(); ++i)
                {
                    if (fieldName != String::FromUtf8(rows_.getColumnName(i)))
                        continue;

                    const auto column = rows_.getColumn(i);
                    if (fieldName == u"PhotoBLOB")
                    {
                        const auto size = column.getBytes();
                        const auto* data = static_cast<const uint8_t*>(column.getBlob());
                        auto bytes = MakeArray<uint8_t>(size);
                        for (int index = 0; index < size; ++index)
                            bytes[index] = data[index];
                        fieldValue = bytes;
                    }
                    else
                    {
                        fieldValue = System::ObjectExt::Box<String>(String::FromUtf8(column.getText()));
                    }
                    return true;
                }
                fieldValue.reset();
                return false;
            }

            SharedPtr<IMailMergeDataSource> GetChildDataSource(String) override { return nullptr; }

        private:
            SQLite::Statement& rows_;
        };

        auto doc = MakeObject<Document>(MyDir + u"Mail merge destination - Northwind employees.docx");
        doc->get_MailMerge()->set_FieldMergingCallback(MakeObject<HandleMergeImageFieldFromBlob>());

        SQLite::Database database((DatabaseDir + u"Northwind.db").ToUtf8String(), SQLite::OPEN_READONLY);
        SQLite::Statement rows(database, "SELECT * FROM Employees ORDER BY EmployeeID");
        doc->get_MailMerge()->ExecuteWithRegions(MakeObject<EmployeeDataSource>(rows));
        doc->Save(ArtifactsDir + u"WorkingWithFields.MailMergeImageFromBlob.docx");
        //ExEnd:MailMergeImageFromBlob

        auto saved = MakeObject<Document>(ArtifactsDir + u"WorkingWithFields.MailMergeImageFromBlob.docx");
        auto shapes = saved->get_FirstSection()->get_Body()->GetChildNodes(NodeType::Shape, true);
        ASSERT_EQ(9, shapes->get_Count());
        for (int i = 0; i < shapes->get_Count(); ++i)
            EXPECT_TRUE(System::ExplicitCast<Shape>(shapes->idx_get(i))->get_HasImage());
    }

    //ExStart:HandleMergeImageFieldFromBlob
    //GistId:533914df569fd0a1003bec94eff1d505
    class HandleMergeImageFieldFromBlob : public IFieldMergingCallback
    {
        void FieldMerging(SharedPtr<FieldMergingArgs>) override {}

        void ImageFieldMerging(SharedPtr<ImageFieldMergingArgs> args) override
        {
            auto bytes = System::ExplicitCast<System::Array<uint8_t>>(args->get_FieldValue());
            if (bytes->get_Length() > 0)
                args->set_ImageStream(MakeObject<System::IO::MemoryStream>(bytes, false));
        }
    };
    //ExEnd:HandleMergeImageFieldFromBlob

    void MailMergeImageField()
    {
        //ExStart:MailMergeImageField
        //GistId:e6cbe9c284f1ab7f49d25fe24a7de4dd
        auto doc = MakeObject<Document>();
        auto builder = MakeObject<DocumentBuilder>(doc);

        builder->Writeln(u"{{#foreach example}}");
        builder->Writeln(u"{{Image(126pt;126pt):stempel}}");
        builder->Writeln(u"{{/foreach example}}");

        doc->get_MailMerge()->set_UseNonMergeFields(true);
        doc->get_MailMerge()->set_TrimWhitespaces(true);
        doc->get_MailMerge()->set_UseWholeParagraphAsRegion(false);
        doc->get_MailMerge()->set_CleanupOptions(MailMergeCleanupOptions::RemoveEmptyTableRows | MailMergeCleanupOptions::RemoveContainingFields |
                                                 MailMergeCleanupOptions::RemoveUnusedRegions | MailMergeCleanupOptions::RemoveUnusedFields);

        doc->get_MailMerge()->set_FieldMergingCallback(MakeObject<WorkingWithFields_::ImageFieldMergingHandler>());
        doc->get_MailMerge()->ExecuteWithRegions(MakeObject<WorkingWithFields_::DataSourceRoot>());

        doc->Save(ArtifactsDir + u"WorkingWithFields.MailMergeImageField.docx");
        //ExEnd:MailMergeImageField

        auto saved = MakeObject<Document>(ArtifactsDir + u"WorkingWithFields.MailMergeImageField.docx");
        auto shapes = saved->get_FirstSection()->get_Body()->GetChildNodes(NodeType::Shape, true);
        ASSERT_EQ(1, shapes->get_Count());
        ASSERT_TRUE(System::ExplicitCast<Shape>(shapes->idx_get(0))->get_HasImage());
    }

    //ExStart:ImageFieldMergingHandler
    //GistId:e6cbe9c284f1ab7f49d25fe24a7de4dd
    class ImageFieldMergingHandler : public IFieldMergingCallback
    {
    private:
        void FieldMerging(SharedPtr<FieldMergingArgs> args) override
        {
            ASPOSE_UNUSED(args);
            //  Implementation is not required.
        }

        void ImageFieldMerging(SharedPtr<ImageFieldMergingArgs> args) override
        {
            auto shape = MakeObject<Shape>(args->get_Document(), ShapeType::Image);
            shape->set_Width(126);
            shape->set_Height(126);
            shape->set_WrapType(WrapType::Square);

            shape->get_ImageData()->SetImage(ImagesDir + u"Barcode.png");

            args->set_Shape(shape);
        }
    };
    //ExEnd:ImageFieldMergingHandler

    //ExStart:DataSourceRoot
    //GistId:e6cbe9c284f1ab7f49d25fe24a7de4dd
    class DataSourceRoot : public IMailMergeDataSourceRoot
    {
    private:
        class DataSource : public IMailMergeDataSource
        {
        public:
            bool MoveNext() override
            {
                bool result = next;
                next = false;
                return result;
            }

            SharedPtr<IMailMergeDataSource> GetChildDataSource(String s) override
            {
                ASPOSE_UNUSED(s);
                return nullptr;
            }

            bool GetValue(String fieldName, SharedPtr<System::Object>& fieldValue) override
            {
                ASPOSE_UNUSED(fieldName);
                fieldValue.reset();
                return false;
            }

            DataSource() : next(true)
            {
            }

        private:
            bool next;

            String get_TableName() override
            {
                return TableName();
            }

            String TableName()
            {
                return u"example";
            }
        };

    public:
        SharedPtr<IMailMergeDataSource> GetDataSource(String s) override
        {
            ASPOSE_UNUSED(s);
            return MakeObject<WorkingWithFields_::DataSourceRoot::DataSource>();
        }
    };
    //ExEnd:DataSourceRoot

    void HandleMailMergeSwitches()
    {
        auto doc = MakeObject<Document>(MyDir + u"Field sample - MERGEFIELD.docx");

        doc->get_MailMerge()->set_FieldMergingCallback(MakeObject<WorkingWithFields_::MailMergeSwitches>());

        const String html = u"<html>\r\n                    <h1>Hello world!</h1>\r\n            </html>";

        doc->get_MailMerge()->Execute(MakeArray<String>({u"htmlField1"}), MakeArray<SharedPtr<System::Object>>({System::ObjectExt::Box<String>(html)}));

        doc->Save(ArtifactsDir + u"WorkingWithFields.HandleMailMergeSwitches.docx");
    }

    //ExStart:HandleMailMergeSwitches
    class MailMergeSwitches : public IFieldMergingCallback
    {
    private:
        void FieldMerging(SharedPtr<FieldMergingArgs> e) override
        {
            if (e->get_FieldName().StartsWith(u"HTML"))
            {
                if (e->get_Field()->GetFieldCode().Contains(u"\\b"))
                {
                    SharedPtr<FieldMergeField> field = e->get_Field();

                    auto builder = MakeObject<DocumentBuilder>(e->get_Document());
                    builder->MoveToMergeField(e->get_DocumentFieldName(), true, false);
                    builder->Write(field->get_TextBefore());
                    builder->InsertHtml(System::ObjectExt::ToString(e->get_FieldValue()));

                    e->set_Text(u"");
                }
            }
        }

        void ImageFieldMerging(SharedPtr<ImageFieldMergingArgs> args) override
        {
            ASPOSE_UNUSED(args);
        }
    };
    //ExEnd:HandleMailMergeSwitches
};

}} // namespace DocsExamples::Mail_Merge_and_Reporting

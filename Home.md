# DocxKtm 
**Kotlin library providing DSL for `docx` creating and docx-templates populating.**

**DocxKtm** is created on the top of the [docx4j](https://www.docx4java.org/trac/docx4j) library for Java.

_Docx-templates part was inspired by awesome Python library [Docxtpl](https://docxtpl.readthedocs.io/en/latest/)._

> `docx` here stands for MS Word 2007 and higher document with a format called [Office Open XML](http://officeopenxml.com/). Office Open XML by MS doesn't similar to [Open Office XML format](https://www.oasis-open.org/2021/06/16/opendocument-v1-3-oasis-standard-published/). Unfortunately.

## Contents:
1. [DSL for new document](#dsl-for-new-document).
    - [Create new document](#create-new-document)
    - [Main parts of the document](#main-parts-of-the-document)

2. [Templates populating](#templates-populating).

## DSL for new document.

### Create new document.

The following code is the simplest example from `docx4j` sources creating a blank `docx` with only text `Hello world`:

```java
public class NewDocxHelloWorld extends AbstractSample {

	public static void main(String[] args) throws Exception {
		
		WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.createPackage();
		MainDocumentPart mdp = wordMLPackage.getMainDocumentPart();
		
		mdp.addParagraphOfText("hello world");
		
		DocumentSettingsPart dsp = mdp.getDocumentSettingsPart(true);
		CTCompat compat = Context.getWmlObjectFactory().createCTCompat(); 
		dsp.getContents().setCompat(compat);
	        compat.setCompatSetting("compatibilityMode", "http://schemas.microsoft.com/office/word", "15");
		
		String filename = System.getProperty("user.dir") + "/OUT_hello_new.docx";
		Docx4J.save(wordMLPackage, new java.io.File(filename), Docx4J.FLAG_SAVE_ZIP_FILE); 
		System.out.println("Saved " + filename);						
	}
}
```

To create similar `docx` with `DocxKtm` use the function `DocxNew`:
```kotlin
DocxNew("hello_world.docx") {
    body {
        paragraph { text("Hello world") }
    }
}
````
The function has the following syntax:
```kotlin
DocxNew(
    filename: String,
    autoSave: Boolean = true,
    pageSize: PageSizePaper = PageSizePaper.A4,
    landscape: Boolean = false
) {
    // your document's content
}
```
`filename` is only mandatory parameter you should to put in. By default the fun will create a new `docx` with portrait 
format, A4 size with specified filename and save it in the end of the function body. 

`PageSizePaper` is enum with the following items you can specify for a new document:
```java
public enum PageSizePaper {

		    LETTER("letter"),
		    LEGAL("legal"),
		    A3("A3"),
		    A4("A4"),
		    A5("A5"),
		    B4JIS("B4JIS");
}
```

### Main parts of the document

Any `docx` created with `DocxKtm` may have three main parts: header, body and footer.
All of them use separated blocks inside the `DocxNew` function body:
```kotlin
DocxNew("parts.docx") {
            header { text("Header of document") }
            body {
                paragraph { text("First block of main text.") }
            }
            footer { 
                text("Footer of document")
                pageNumber()
            }
        }
```
For purposes of simplicity the header and footer have only one paragraph inside but you still can define any number of text blocks with different styles. The funciton `pageNumber` may be used inside any Paragraph block at the document.

## Templates populating.


***
(c) Alex Maryin, 2023.
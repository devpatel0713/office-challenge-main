/* global Word */

export async function redactDocument(): Promise<void> {
    await Word.run(async (context) => {
      const doc = context.document as any;
  
      // Enable Track Changes (Word API 1.5)
      if (typeof doc.trackRevisions === "boolean") {
        doc.trackRevisions = true;
      }
  
      // Add confidential header
      const section = context.document.sections.getFirst();
      const header = section.getHeader("Primary");
  
      header.insertParagraph(
        "CONFIDENTIAL DOCUMENT",
        Word.InsertLocation.start
      );
  
      const body = context.document.body;
  
      const patterns = [
        { regex: /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/i, label: "[REDACTED EMAIL]" },
        { regex: /\b\d{3}-\d{2}-\d{4}\b/, label: "[REDACTED SSN]" },
        { regex: /\b(\+?\d{1,2}[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{4}\b/, label: "[REDACTED PHONE]" }
      ];
  
      for (const { regex, label } of patterns) {
        const results = body.search(regex.source, { matchCase: false });
        results.load("items");
        await context.sync();
  
        results.items.forEach(range => {
          range.insertText(label, Word.InsertLocation.replace);
        });
      }
  
      await context.sync();
    });
  }
  
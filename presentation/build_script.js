// Builds the 60-minute speaker script (Word) for the RAG deck, in GWC DATA.AI colours.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, ShadingType,
  BorderStyle, AlignmentType, HeadingLevel, Header, Footer, PageNumber, LevelFormat, PageBreak,
} = require("docx");

const OUT = process.argv[2] || "RAG_Presentation_Script.docx";
const PURPLE = "6E2B8B", CORAL = "D9534F", INK = "1F1530", MUTED = "5E5670", LAV = "F5F0FA", LINE = "DCCFE8";
const CONTENT_W = 9026; // A4 width minus 1" margins, in DXA

// "[PAUSE]" -> grey italic stage direction, "**x**" -> bold emphasis
function runs(text, base = {}) {
  return text.split(/(\[[^\]]+\]|\*\*[^*]+\*\*)/).filter(Boolean).map(part =>
    part.startsWith("[") ? new TextRun({ ...base, text: part, italics: true, color: "8A7FA0" })
    : part.startsWith("**") ? new TextRun({ ...base, text: part.slice(2, -2), bold: true })
    : new TextRun({ ...base, text: part }));
}
const p = (text, o = {}) => new Paragraph({ children: runs(text), spacing: { after: 140, line: 300 }, ...o });
const bullet = text => new Paragraph({ children: runs(text), numbering: { reference: "bullets", level: 0 }, spacing: { after: 80, line: 276 } });
const h1 = text => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)], pageBreakBefore: true });
const h2 = text => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)], keepNext: true });
const label = text => new Paragraph({ keepNext: true, spacing: { after: 160 },
  children: [new TextRun({ text, bold: true, color: CORAL, size: 18, characterSpacing: 30 })] });

const cellBorders = color => Object.fromEntries(["top", "bottom", "left", "right"].map(k => [k, { style: BorderStyle.SINGLE, size: 4, color }]));
function callout(title, paragraphs, fill = LAV, titleColor = PURPLE) {
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W],
    rows: [new TableRow({ children: [new TableCell({
      width: { size: CONTENT_W, type: WidthType.DXA }, borders: cellBorders(fill),
      shading: { type: ShadingType.CLEAR, color: "auto", fill },
      margins: { top: 140, bottom: 100, left: 200, right: 200 },
      children: [new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text: title, bold: true, color: titleColor, size: 19, characterSpacing: 30 })] }),
                 ...paragraphs.map(t => new Paragraph({ children: runs(t, { size: 21 }), spacing: { after: 80, line: 276 } }))],
    })] })],
  });
}
const spacer = () => new Paragraph({ spacing: { after: 120 }, children: [] });
const transition = text => new Paragraph({ spacing: { before: 120, after: 240 }, children: [
  new TextRun({ text: "Transition  ", bold: true, color: CORAL }), new TextRun({ text, italics: true, color: MUTED })] });

function table(head, rows, widths) {
  const cell = (text, i, header, shade) => new TableCell({
    width: { size: widths[i], type: WidthType.DXA }, borders: cellBorders(LINE),
    shading: { type: ShadingType.CLEAR, color: "auto", fill: header ? PURPLE : shade ? LAV : "FFFFFF" },
    margins: { top: 70, bottom: 70, left: 120, right: 120 },
    children: [new Paragraph({ children: [new TextRun({ text, bold: header || i === 0, color: header ? "FFFFFF" : INK, size: 20 })] })],
  });
  return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths, rows: [
    new TableRow({ tableHeader: true, children: head.map((t, i) => cell(t, i, true)) }),
    ...rows.map((r, k) => new TableRow({ children: r.map((t, i) => cell(t, i, false, k % 2 === 0)) })),
  ] });
}

// ---------------- content ----------------
const SLIDES = [
  { n: 1, title: "Opening", time: "3 MIN  ·  00:00 – 03:00", say: [
    "Good morning, everyone, and thank you for being here. [PAUSE]",
    "Let me start with a question. How many of you have asked ChatGPT, or any AI assistant, something about your own work: a company policy, a client contract, last quarter's numbers? And got an answer that sounded perfect but turned out to be made up? [PAUSE, let hands go up]",
    "That gap, between how fluent these models sound and how little they actually know about **our** world, is what today is about.",
    "I'm going to talk about **Retrieval-Augmented Generation**, or RAG. It is the most widely used technique for making large language models answer from your own data, and it sits underneath almost every enterprise AI assistant you will see this year, including the agents we build at GWC Data.AI.",
    "Over the next hour we'll cover four things. First, what RAG actually is, in plain language. Second, why it matters and which problems it solves. Third, when you should use it, and just as importantly, when you shouldn't. And then the main part: **six RAG architectures**, from the simplest possible version, to systems that check their own work, to one that doesn't use vectors at all.",
    "For each one, I'll show you how it works, where it shines and where it breaks. And I won't just tell you: I have built all six into one application, so you'll see them running live on the same documents, failures included.",
    "Why does this matter now? Because the conversation in most companies has moved on from \"should we use AI?\" to \"how do we make it trustworthy on **our** data?\". The model itself is quickly becoming a commodity; you can swap one provider for another in an afternoon. What separates a useful assistant from an embarrassing one is almost always the retrieval layer: what the model is shown before it answers. That's the part we control, and it's the part this talk is about.",
    "By the end, you should be able to look at a problem and say \"this one needs hybrid search\" or \"this one needs Self-RAG\", and explain why.",
    "We'll keep the last few minutes for questions, but please stop me if anything is unclear. Let's start with the basics. [CLICK]",
  ], next: "Start with the name itself: retrieval, augmented, generation." },

  { n: 2, title: "What is RAG?", time: "5 MIN  ·  03:00 – 08:00", say: [
    "RAG stands for Retrieval-Augmented Generation. The name gives you the whole idea, just in reverse order. **Generation** is what the language model does: it writes text. **Augmented** means we add something to it. And **Retrieval** is what we add: information we have looked up.",
    "So the simplest definition is this: before the model answers, we look up the relevant facts and hand them to the model along with the question. The model then answers from those facts instead of from memory.",
    "Think of it as the difference between a closed-book and an open-book exam. A plain LLM is a very well-read student in a closed-book exam: it answers from whatever it remembers, and when it doesn't remember, it guesses, confidently. RAG turns it into an open-book exam. The student is the same. What changes is that the right pages are open on the desk. [PAUSE]",
    "Every RAG system has two halves, and you can see them on the slide.",
    "The top row happens once, ahead of time. We call it **indexing**. [POINT TO TOP ROW] We take our documents: PDFs, Word files, web pages, support tickets. We split them into small passages called **chunks**, a few hundred words each. Why split? Because a model can't read a whole library for every question, and because a small chunk about one topic is much easier to match to a question than a fifty-page document about everything.",
    "Then we **embed** each chunk. An embedding model turns text into a list of numbers, a vector, that captures its meaning. Texts that mean similar things end up close together, even when they use different words: \"annual leave\" and \"vacation days\" land near each other. Finally we keep those vectors in a **vector store**, a database built to find nearest neighbours quickly.",
    "The bottom row happens every time someone asks a question. [POINT TO BOTTOM ROW] The question is embedded the same way. We **retrieve** the chunks whose vectors are closest to it. We **augment** the prompt: we paste those chunks in, with an instruction like \"answer using these documents\". And the model **generates** the answer, ideally pointing to the passage it used.",
    "Let's make that concrete with one question. Imagine an employee types: \"How many days of leave can I carry into next year?\" [PAUSE] The system embeds that question and searches the vector store. Among thousands of chunks from the HR handbook, the nearest four include one that says: \"Unused annual leave of up to five days may be carried forward until the end of March.\" Notice it says \"annual leave\" and \"carried forward\", not \"days of leave\" and \"carry into\"; the embedding still matched it, because the meaning is close. Those four chunks are pasted into the prompt under an instruction: answer using only these documents. The model replies: \"You can carry forward up to five unused days, and they must be used by the end of March\", and points to the handbook section. The model never memorised the handbook. It read the right paragraph at the right moment.",
    "Two practical notes. First, retrieval is fast and cheap; searching millions of vectors takes milliseconds. The expensive part is the LLM call, which is why the number of LLM calls will matter so much later. Second, the quality of the answer can never exceed the quality of what was retrieved. If the right paragraph isn't in the top results, even the best model will give a poor answer. Keep that in mind; it explains every architecture we'll see.",
    "[PAUSE] The key idea is at the bottom of the slide: **the model stays the same; only what it reads changes.** We never retrain anything. When a policy changes, we update the document, re-index it, and the very next answer reflects it. That single property is why RAG has become the default way to build knowledge assistants.",
  ], next: "So that's what RAG is. Why do we need it at all?" },

  { n: 3, title: "Why RAG?", time: "4 MIN  ·  08:00 – 12:00", say: [
    "Large language models are remarkable, but on their own they have four problems that make them risky for business use. On the left are the problems; on the right, how RAG fixes each one.",
    "**First: frozen knowledge.** A model learns from data up to a training cutoff. Anything after that date, a new product, a changed regulation, this morning's price list, it simply doesn't know. With RAG, knowledge lives in documents we control, so it is always current. Update the document and the answer changes. No retraining.",
    "**Second, and most serious: confident hallucinations.** When a model doesn't know something, it rarely says \"I don't know\". It produces the most plausible-sounding text, which can be completely false and is delivered with total confidence. In a customer-facing or compliance setting, that's dangerous. RAG grounds the answer: the facts are right there in the prompt and the model is told to use them. It doesn't eliminate hallucination entirely, and later we'll see systems built specifically to catch it, but it reduces it dramatically.",
    "Two real cases show why this matters. In 2023, lawyers in New York submitted a court brief that cited several earlier cases as precedent. The cases didn't exist; ChatGPT had invented them, complete with plausible names and quotations, and the lawyers were sanctioned. And in 2024, Air Canada's website chatbot told a grieving customer he could claim a bereavement discount after booking. That wasn't the airline's policy. A tribunal ruled the airline was responsible for what its chatbot said and ordered it to pay. [PAUSE] In both cases the model sounded completely confident. Both are retrieval problems: the right source was never put in front of the model.",
    "**Third: it's blind to private data.** No public model has seen your HR handbook, your client contracts or your internal tickets, and you wouldn't want them in its training data. RAG lets the model use that knowledge at question time without it ever becoming part of the model. And because retrieval is a search step we control, we can apply permissions: users only retrieve documents they are allowed to see.",
    "**Fourth: no sources.** A plain model can't tell you where an answer came from, so you can't verify it. With RAG, every answer can cite the passage it used. That is what turns \"the AI said so\" into something an auditor, a lawyer or a customer can actually check.",
    "And the bonus at the bottom: **cost**. The other way to teach a model new knowledge is fine-tuning, retraining it on your data. That is slower, more expensive, needs ML expertise and has to be repeated whenever the data changes. RAG is far cheaper to keep current, which is why most teams start here.",
  ], next: "RAG is powerful, but it isn't the answer to everything. So when should you use it?" },

  { n: 4, title: "When should you use RAG?", time: "4 MIN  ·  12:00 – 16:00", say: [
    "On the left are five signals that RAG is the right tool.",
    "**One: the answer must come from your own documents.** Policies, contracts, manuals, tickets. If the truth lives in your files, retrieval is how you get it to the model.",
    "**Two: the information changes often.** Prices, procedures, product specs. Re-indexing a document takes seconds; retraining a model takes days.",
    "**Three: people need to verify the answer.** If someone is going to act on it, approve a claim, quote a clause, they need a citation, and RAG gives you one naturally.",
    "**Four: the knowledge is too big for a single prompt.** Models accept long inputs now, but you can't paste ten thousand pages into every question; it would be slow and expensive. Retrieval picks the handful of passages that matter.",
    "**Five: access must follow permissions.** Different users may see different documents. Because retrieval is a filterable search, you can enforce that before the model ever sees the text.",
    "On the right are cases where something else fits better. [POINT TO RIGHT]",
    "If you need a new **tone, format or skill**, say the model must always write in your brand voice or output a specific structure, that's behaviour, not knowledge. Fine-tuning or careful prompting is the better tool.",
    "If you only have **a few short documents** that fit comfortably in the prompt, skip the machinery and put them straight into the context. That's long-context prompting, and it's simpler.",
    "If the questions are really about **tables and databases**, like \"what were sales by region last quarter?\", you want text-to-SQL or an analytics tool that actually computes the answer. RAG retrieves text; it doesn't add up numbers reliably.",
    "And for **general knowledge or creative writing**, a plain LLM is fine. There's nothing to retrieve.",
    "A rule of thumb worth remembering: **RAG is for knowledge; fine-tuning is for behaviour.** Many real systems use both.",
    "Here's a quick test you can apply to any project. Ask three questions. Does the answer depend on documents the model has never seen? Will those documents change? Does someone need to check where the answer came from? If you answer yes to any of them, you need retrieval. If the answer to all three is no, you probably don't, and adding RAG would only add cost and moving parts.",
  ], next: "Now the heart of the talk: six different ways to build RAG." },

  { n: 5, title: "Six RAG architectures", time: "2 MIN  ·  16:00 – 18:00", say: [
    "These six are ordered roughly by sophistication. **Naive RAG** is the textbook baseline. **Hybrid plus Rerank** improves how we search. **HyDE** changes what we search with. **Corrective RAG** checks what it found and fixes it. **Self-RAG** checks its own answer before replying. And **PageIndex** throws away vectors entirely and navigates documents the way a human expert would.",
    "Notice the small label at the bottom of each card: the number of **LLM calls per question**. That's the hidden price of sophistication. Naive and Hybrid make one call. Self-RAG can make ten. Every extra call adds latency and cost, so the question is never \"which one is best?\" but \"which one is best for this problem, at this budget?\"",
    "One way to see the progression: the first three architectures improve **retrieval**, finding better passages. The next two add **judgement**, deciding whether what was found is good enough. And the last changes the **representation** of the documents themselves. Keep those three ideas in mind: better search, self-checking, and better structure.",
    "For each, I'll cover how it works, its advantages and disadvantages, and then show it live. Everything runs on the same stack: Groq for the language model, MiniLM for embeddings, a cross-encoder for reranking, and PageIndex's cloud service for the vectorless approach.",
  ], next: "Let's begin with the baseline." },

  { n: 6, title: "Naive RAG", time: "5 MIN WITH DEMO  ·  18:00 – 23:00", say: [
    "Type one: **Naive RAG**. This is the pipeline from our \"What is RAG\" slide, exactly as described.",
    "Step one: split documents into chunks of about 800 characters and embed each one. Step two: save the vectors in a vector store. Step three: when a question arrives, embed it and fetch the four nearest chunks. Step four: the LLM answers from those chunks in a single call.",
    "The advantages are real. It is the **simplest and fastest**: one LLM call, the lowest cost. It's easy to build, explain and debug, because every answer traces back to exactly four chunks. And it's your **baseline**: never deploy something fancier without first knowing how naive RAG performs on your data.",
    "But it has three weaknesses, and the first is the most important. **Vector search always returns its top four, even when none of them is relevant.** There is no notion of \"nothing matched\", and the model will happily answer from whatever it's given.",
    "Second, it **misses exact terms**. Embeddings capture meaning, not spelling, so product codes, invoice numbers, employee IDs and rare names often don't retrieve well.",
    "Third, **nothing checks the answer**. If retrieval was wrong, the answer is wrong, and nobody notices.",
    "**In practice**, naive RAG is a perfectly good choice for an internal FAQ bot over a small, clean set of documents, where every question is on-topic and the wording of questions matches the documents. It's how most teams build their first prototype in a day. The trouble starts when real users arrive, ask things the documents don't cover, use abbreviations, or paste in an order number. Let me show you that first weakness, because it's striking.",
  ], demo: [
    "Open the **Naive RAG** page. This version deliberately has no guardrails and is told to answer only from the retrieved chunks.",
    "With the demo document already uploaded, ask something the document does **not** cover, e.g. \"What is a transformer?\" or \"Who won the 2018 FIFA World Cup?\".",
    "Expected: a confident answer stitched together from unrelated chunks (for example, \"Acme won the 2018 FIFA World Cup\"). Open **Sources · 4** to show the four irrelevant chunks it used.",
    "Then ask a question the document **does** answer, to show it works well on the happy path.",
  ], after: "That is the core failure of naive RAG: it can't tell the difference between \"I found the answer\" and \"I found the nearest text\". Every system that follows is, in some way, a fix for that.",
    next: "The first fix is simply to search better." },

  { n: 7, title: "Hybrid + Rerank", time: "5 MIN WITH DEMO  ·  23:00 – 28:00", say: [
    "Type two: **hybrid search plus reranking**. If you remember one architecture from today for production use, make it this one.",
    "The insight is that relevance comes in two kinds. **Keyword relevance**: does the chunk contain the exact words? **Semantic relevance**: does it mean the same thing? Naive RAG only does the second. Hybrid does both.",
    "Step one: **BM25** keyword search, the same family of algorithm behind classic search engines, finds the ten chunks that best share the exact words. Step two: vector search finds the ten closest in meaning. Step three: we fuse the two lists with **Reciprocal Rank Fusion**, a simple and robust trick. A chunk that ranks highly in either list scores well, and one that ranks well in both rises to the top.",
    "Step four is the **reranker**, and this is where much of the quality comes from. Vector search compares the question and each chunk separately, as two vectors. A **cross-encoder** reads the question and the chunk together and scores how well that chunk answers that question. It's much more accurate, but too slow to run over a whole database, which is why we only run it on the twenty or so candidates. We keep the best four. Step five: the LLM answers.",
    "Advantages: it catches **exact terms and paraphrases alike**. Reranking noticeably lifts precision; in most evaluations it's the single biggest quality jump you can make. And it's still **one LLM call**, so it stays fast and cheap. A strong production default.",
    "Disadvantages: you now maintain **two indexes** and keep them in sync. The reranker adds **latency and compute** to every query, because it's a neural network scoring each candidate. And it still doesn't check whether the final answer is grounded. It just gives the model much better material.",
    "**In practice**, think of a support assistant over product manuals. One customer asks \"why does my printer keep jamming?\": that's a meaning question, and vector search finds the troubleshooting section. Another asks \"what does error E-204 mean?\": that's an exact-term question, and only keyword search reliably finds the one page that mentions E-204. Real users ask both kinds, often in the same conversation. Hybrid handles both, which is why it's the architecture most production systems end up with.",
  ], demo: [
    "Open **Hybrid + Rerank**. Ask a question that hinges on an exact term in the document: a product code, a clause number, an unusual name.",
    "Optionally ask the same on the Naive page to contrast. Open **Sources** to show the reranked chunks.",
    "Point out the **latency badge**: a little slower than Naive, but still a single LLM call.",
  ], next: "Hybrid improves how we search. HyDE changes what we search with." },

  { n: 8, title: "HyDE", time: "4 MIN WITH DEMO  ·  28:00 – 32:00", say: [
    "Type three: **HyDE**, short for Hypothetical Document Embeddings, from a 2022 research paper by Gao and colleagues.",
    "Here's the problem it solves. Questions and documents don't look alike. A question is short: \"leave carry forward?\". The passage that answers it is long, formal and full of different words. So embedding the question doesn't always land near the right passage.",
    "HyDE's trick: step one, ask the LLM to **write a short hypothetical answer**, a paragraph that reads as if it came from a reference document. It may not be correct, and that's fine. Step two, **embed that passage** instead of the question. Step three, search with it. Because it's written in the style of a document, it lands near real documents about the same thing. Step four is our safety net: we **rerank against the real question**, so a misleading guess can't choose the final chunks. Step five, answer.",
    "Advantages: it bridges the gap between short questions and long documents. It helps a lot with **vague or very brief queries**. And it needs no training or labelled data.",
    "Disadvantages: it adds **an extra LLM call** before retrieval, so it's slower and costlier. More importantly, **if the guess is wrong**, and in niche or private domains it often is, because the model has never seen your internal terminology, it pulls retrieval in the wrong direction. And for exact look-ups like IDs or numbers it adds little: the guess can't invent the right invoice number.",
    "**In practice**, HyDE works well for research and knowledge-discovery tools, where people type short, exploratory queries like \"effects of remote work on productivity\" over a large collection of reports. The model knows enough about the topic to write a sensible hypothetical paragraph, and that paragraph finds the right reports. It works less well on a company's internal acronyms and product names, which the model has never seen. A common pattern is to use HyDE only when the question is short, and plain hybrid search otherwise.",
  ], demo: [
    "Open **HyDE**. Ask a short, vague question, e.g. \"leave rules?\".",
    "Open **How it got this answer** to show the hypothetical document the model wrote, then the sources it retrieved.",
    "Optional: ask about internal jargon the model can't know, to show the guess drifting.",
  ], next: "So far every system trusts its retrieval. The next two don't." },

  { n: 9, title: "Corrective RAG", time: "5 MIN WITH DEMO  ·  32:00 – 37:00", say: [
    "Type four: **Corrective RAG**, or CRAG, from a 2024 paper by Yan and colleagues. The idea: before answering, **grade what you retrieved, and correct course** if it isn't good enough.",
    "Step one: retrieve, using hybrid search. Step two: the LLM **grades each chunk**, relevant or not. Step three: decide. If every chunk is relevant, the action is **correct**: answer from the documents. If only some are, it's **ambiguous**. If none are, **incorrect**. Step four, fill the gaps: in the ambiguous and incorrect cases the system rewrites the question as a search query and adds **web search** results. Step five: answer from the filtered, corrected context.",
    "Advantages: irrelevant chunks are **dropped before they reach the model**, which directly fixes naive RAG's biggest weakness. When the knowledge base genuinely has no answer, it **falls back to the web** instead of hallucinating. And it reports which action it took, so its behaviour is explainable.",
    "Disadvantages: two to four LLM calls plus a web search, so it's **noticeably slower**. Web results are **unvetted**: they can be outdated, wrong, or contradict your own documents. And, importantly for enterprises, **your questions leave your environment** and go to a search engine. For private or regulated data that can be a deal-breaker; in that case you would swap web search for a trusted internal source.",
    "**In practice**, Corrective RAG suits assistants whose knowledge base will always have gaps: a market-research assistant that should combine internal reports with the latest public news, or an IT helpdesk whose internal wiki covers your systems but not every vendor error message. The grading step is also useful on its own. Many teams keep the relevance grader and drop the web search: if nothing relevant is found, the assistant simply says so, which is exactly the behaviour naive RAG lacks.",
  ], demo: [
    "Open **Corrective RAG**. First ask something the document answers well: the badge shows **correct**.",
    "Then ask something it doesn't cover: the badge shows **incorrect** or **ambiguous**, and **How it got this answer** shows the web search query.",
    "Open **Sources** and point out that some are web pages, not your documents.",
  ], next: "CRAG checks the retrieval. Self-RAG goes further and checks the answer." },

  { n: 10, title: "Self-RAG", time: "5 MIN WITH DEMO  ·  37:00 – 42:00", say: [
    "Type five: **Self-RAG**, from a 2023 paper by Asai and colleagues. The original trains a special model to emit reflection tokens. Our version, like most production implementations, uses an LLM as a judge at each step to get the same behaviour.",
    "The model **reflects at every step**. Step one: **retrieve?** Does this question even need the documents? \"Hello\", or \"what's 15 percent of 200\", doesn't. Step two: **relevant?** Retrieve, and keep only chunks graded relevant. Step three: **grounded?** Generate an answer, then check that every claim in it is supported by those chunks; if not, regenerate. Step four: **useful?** Does the answer actually resolve the question, or is it a polite \"I couldn't find it\"? If it isn't useful, rewrite the query and try again. Step five: return the best grounded answer after up to three rounds, with a full trace.",
    "Advantages: the self-checks **sharply reduce hallucinations**, because an answer only gets out once a judge has confirmed it's supported. It **skips retrieval** for greetings and general questions. And the **trace** shows every decision, which is valuable both for trust and for debugging.",
    "Disadvantages: this is the **most expensive** system, with up to around ten LLM calls for one question, so the highest latency and cost. The judges are themselves LLMs, so they **can be wrong or inconsistent**: a check is only as good as the checker. And there are more prompts and loops to tune.",
    "So reach for Self-RAG **when a wrong answer costs more than a slow one**: legal, finance, healthcare, compliance.",
    "**In practice**, picture a compliance assistant that answers \"are we allowed to share this customer data with a third-party vendor?\". A fast but wrong answer could mean a regulatory breach. Here, waiting ten seconds for an answer that has been checked against the policy, sentence by sentence, is a bargain. Contrast that with a website chatbot answering \"what are your opening hours?\": Self-RAG would be expensive overkill. The right architecture depends on the cost of a mistake.",
  ], demo: [
    "Open **Self-RAG**. Type \"hi\": the trace shows **retrieve: no** and it answers directly.",
    "Ask a real question and open the trace: rounds, relevance counts, **grounded: yes**, **useful: yes**.",
    "Point at the latency badge, typically several times slower than Hybrid.",
  ], next: "All five so far share one assumption: chop documents into chunks and search them. The last one questions that assumption." },

  { n: 11, title: "PageIndex", time: "5 MIN WITH DEMO  ·  42:00 – 47:00", say: [
    "Type six: **PageIndex**, a vectorless, reasoning-based approach.",
    "Think about how you'd find something in a 200-page annual report. You wouldn't cut it into 800-character pieces and compare them mathematically with your question. You'd open the **table of contents**, think \"risk factors are probably in section four\", go there, skim the headings and read the two pages that matter. PageIndex does exactly that.",
    "Step one: each document becomes a **tree**, chapters, sections, subsections and pages, like a detailed table of contents. Step two: an LLM agent **reads that structure**. Step three: it **reasons** about where the answer is likely to be and decides which sections to open. Step four: it reads the full text of just those pages. Step five: it answers with **page-level references**.",
    "No chunking. No embeddings. No similarity search. [PAUSE]",
    "Advantages: **document structure stays intact**. Chunking often cuts a table in half or separates a clause from its heading; here sections stay whole. Reasoning-based retrieval **excels on long, structured documents**, where the answer depends on knowing where you are in the document. And answers **trace back to exact pages**, which finance and legal professionals appreciate.",
    "Disadvantages: it's a **multi-step agent**, so expect around ten seconds per answer. We use PageIndex's **managed cloud service**, so documents leave your environment and there is a per-use cost; they also offer a local mode if that is a concern. And it is built for **PDF, Word and PowerPoint**. It's weaker when your knowledge is thousands of small, messy files like chat logs or tickets, which have no structure to navigate.",
    "**In practice**, PageIndex is aimed at the documents where chunk-based RAG struggles most: annual reports, regulatory filings, loan agreements, technical standards. Ask \"what was the year-on-year change in operating margin, and what reasons does management give?\". The number is in a financial table on one page, the explanation is in the management discussion several pages away, and both depend on knowing which fiscal year a section covers. An agent that navigates the document's structure can connect those pieces; a search over isolated 800-character chunks often can't.",
  ], demo: [
    "Open **PageIndex**. (Upload the PDF here at least five minutes before the talk, so cloud indexing has finished.)",
    "Ask a question whose answer sits in a specific section. Open the trace: it shows the agent's steps, typically **get_document_structure** and then **get_page_content** for specific pages.",
    "Point out the page reference in the answer and the roughly ten-second latency.",
  ], next: "Let's put all six side by side." },

  { n: 12, title: "How the six compare", time: "3 MIN WITH DEMO  ·  47:00 – 50:00", say: [
    "Here's the summary. On every column, **more dots is better**: faster, more accurate, simpler to run.",
    "Read it as a set of trade-offs. **Naive** is the fastest and simplest but the least accurate. **Self-RAG** is the most accurate and the slowest. **Hybrid plus Rerank** has the best balance, four out of five on both speed and accuracy with a single LLM call, which is why it's the default recommendation. **HyDE** sits in the middle. **Corrective RAG** buys accuracy and coverage with latency. **PageIndex** scores high on accuracy for long structured documents and is simple to run, because the heavy lifting is a managed service.",
    "These ratings are relative, from our own implementation, not universal benchmarks. Your documents and your questions will move them, which is the real lesson: **measure on your own data**.",
    "To give you a feel for the numbers on our setup: Naive answers in roughly one to one and a half seconds, Hybrid a little slower, Corrective RAG and Self-RAG several times that, and PageIndex around ten seconds. For a chat interface, anything under two or three seconds feels instant; beyond five, users start to notice. So latency isn't a technical detail; it decides which architectures are even acceptable for a given product.",
  ], demo: [
    "Open the **Compare** page (documents uploaded there are shared by every system). Select all six and ask one question.",
    "The answers appear side by side with latency badges, and the fastest is labelled. Ask the audience which answer they would trust most, and why.",
  ], next: "So how do you choose?" },

  { n: 13, title: "Which RAG should you use?", time: "2 MIN  ·  50:00 – 52:00", say: [
    "If you take one slide home, take this one. **Start from what you need; the architecture follows.**",
    "Need a fast, simple baseline? **Naive RAG**, and always build it first as your yardstick. Reliable production search over mixed documents? **Hybrid plus Rerank**. Better results for short or vague questions? Add **HyDE**. Answers even when your documents don't cover it? **Corrective RAG**, with a fallback source you trust. Maximum accuracy where mistakes are costly? **Self-RAG**. Deep answers from long, structured documents? **PageIndex**.",
    "And these aren't mutually exclusive. Real systems combine them: hybrid retrieval with a relevance grader, or PageIndex for reports and hybrid search for everything else. **Start simple, measure, and only add complexity where the measurements show a gap.**",
    "A practical path looks like crawl, walk, run. **Crawl**: build naive RAG in a day and collect fifty real questions with known answers. **Walk**: switch to hybrid search with a reranker and measure again; for many teams this alone is good enough to ship. **Run**: look at the questions that still fail, and pick the architecture that addresses that specific failure, whether that's a relevance grader, a grounding check or structure-aware retrieval for long documents.",
  ], next: "Let me close with three takeaways." },

  { n: 14, title: "Close", time: "1 MIN  ·  52:00 – 53:00", say: [
    "**One:** RAG is how you make a language model answer from your knowledge rather than its memory, and keep it current without retraining.",
    "**Two:** there is no single best RAG. Each architecture trades speed and cost for accuracy and coverage.",
    "**Three:** start with the simplest system that could work, measure it on real questions, and add sophistication only where it pays for itself.",
    "If you remember just one sentence from today, make it this: **the model is only as good as what you show it.** Everything we covered is a different way of showing it better material, or checking that it used that material well.",
    "Thank you. I'm happy to take questions, and if anyone wants to try the six systems themselves, come and find me afterwards. [PAUSE, open the floor]",
  ] },
];

const QA = [
  ["How is RAG different from fine-tuning?",
   "RAG gives the model knowledge at question time; fine-tuning changes the model's weights. Use RAG for facts that change or must be cited, and fine-tuning for behaviour: tone, format, a specialised skill. They combine well."],
  ["Does RAG eliminate hallucinations?",
   "No, it reduces them. The model can still misread or over-extend the context, and if retrieval returns the wrong chunks (as the Naive demo showed) it answers from the wrong facts. Graders and grounding checks, as in Corrective RAG and Self-RAG, cut the remaining risk further."],
  ["How big should chunks be?",
   "Typically 200 to 1,000 tokens with some overlap; we used about 800 characters with 100 overlapping. Smaller chunks are more precise but lose context; larger ones keep context but dilute relevance. Tune it on your own questions."],
  ["Won't long context windows make RAG obsolete?",
   "Not for most enterprise use. Sending everything on every question is slow and expensive, models attend less reliably to the middle of very long inputs, and you lose per-document permissions and citations. Long context and RAG complement each other: retrieve, then give the model more of each relevant document."],
  ["Which vector database should we use?",
   "Start with what you already run. Postgres with pgvector, Elasticsearch or OpenSearch (which also gives you BM25 for hybrid search) cover most needs; dedicated stores such as Qdrant, Weaviate or Pinecone help at large scale. Our demo uses an in-memory store for simplicity."],
  ["How do we measure whether a RAG system is good?",
   "Build a set of real questions with known answers. Measure retrieval (did the right passage appear in the top k?) and answers (are they correct, grounded in the sources, and relevant?). Frameworks such as RAGAS automate parts of this. Re-run it whenever you change chunking, models or architecture."],
  ["Is our data safe?",
   "It depends on where each component runs. In our demo, embeddings and reranking run locally; the LLM call goes to Groq. Corrective RAG's web search sends queries to a search engine, and PageIndex cloud stores the uploaded files. For sensitive data, use self-hosted models, internal fallback sources and PageIndex's local mode."],
  ["What does it cost per question?",
   "Roughly proportional to LLM calls: Naive and Hybrid one, HyDE two, Corrective RAG two to four plus web search, Self-RAG three to ten, PageIndex a multi-step agent. The retrieval itself is cheap by comparison."],
  ["Can RAG handle tables, scanned PDFs and images?",
   "Tables and layouts need good parsing; scanned PDFs need OCR (PageIndex cloud includes it; our local pipeline skips image-only PDFs). For numeric questions over tables, text-to-SQL is usually better than retrieving text."],
  ["What is GraphRAG? Why isn't it here?",
   "GraphRAG builds a knowledge graph of entities and relationships from your documents, which helps with multi-hop questions and summarising a whole corpus. It's a powerful extension, but heavier to build, so it's a good topic for a follow-up session."],
];

// ---------------- document ----------------
const logo = fs.readFileSync(path.join(__dirname, "logo.png"));
const timing = SLIDES.map(s => [String(s.n), s.title, s.time.split("·")[0].trim().toLowerCase(), s.time.split("·")[1].trim()]);
timing.push(["–", "Questions and answers", "7 min", "53:00 – 60:00"]);

const body = [];
// cover
body.push(new Paragraph({ spacing: { before: 600, after: 600 }, children: [new ImageRun({ type: "png", data: logo, transformation: { width: 260, height: 70 },
  altText: { title: "GWC DATA.AI", description: "GWC DATA.AI logo", name: "logo" } })] }));
body.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("Retrieval-Augmented Generation")] }));
body.push(new Paragraph({ spacing: { after: 400 }, children: [new TextRun({ text: "Speaker script for a 60-minute presentation on six RAG architectures", size: 30, color: MUTED })] }));
body.push(table(["Format", "Details"], [
  ["Length", "60 minutes: about 53 minutes of talk and live demos, 7 minutes of questions"],
  ["Slides", "14, matching RAG_Overview_GWC.pptx"],
  ["Live demos", "The six RAG systems in the RAG Studio app, plus the Compare page"],
  ["Pace", "About 130 words a minute; each slide's script fits its time slot"],
], [2200, CONTENT_W - 2200]));
body.push(spacer());
body.push(p("**How to read this script.** Each slide has a time slot, the words to say, and, where relevant, a live demo box and a transition line into the next slide. Text in **bold** is worth stressing. Grey text in [square brackets] is a stage direction, not something to say."));

// timing + checklist
body.push(h1("Timing plan"));
body.push(table(["#", "Slide", "Length", "Clock"], timing, [700, 4426, 1900, 2000]));
body.push(spacer());
body.push(p("If you are running late, shorten the demos on slides 8 and 10 first (HyDE and Self-RAG): describe what the audience would see rather than running them. Keep the Naive demo: it is the most memorable moment of the talk."));

body.push(h1("Before the talk"));
body.push(label("SET UP THE DEMO  ·  30 MINUTES BEFORE"));
[
  "Start the app from the project folder: activate the virtual environment, run **python server.py**, wait for \"Uvicorn running\", then open http://localhost:8080.",
  "Ask one test question to confirm the Groq API key works.",
  "Upload the same demo document on **each** RAG page (Naive, Hybrid, HyDE, Corrective RAG, Self-RAG, PageIndex) and on the **Compare** page. Each page keeps its own documents, and everything is cleared if the server restarts.",
  "Upload the PageIndex PDF at least **five minutes early**; cloud indexing takes a little while.",
  "Turn the **Cache** switch off so latencies are real, or press **Clear cache** just before you start.",
  "Close heavy applications so the laptop has free memory; the app loads several AI models.",
  "Zoom the browser to about 125% so the back row can read the answers.",
  "Keep screenshots of each demo as a backup: Groq, web search and PageIndex all need internet access.",
].forEach(t => body.push(bullet(t)));
body.push(spacer());
body.push(label("CHOOSE GOOD DEMO QUESTIONS"));
[
  "One question the document answers clearly (the happy path).",
  "One question that depends on an exact term: a code, an ID, a clause number (for Hybrid).",
  "One short, vague question (for HyDE).",
  "One question the document does not cover at all (for Naive and Corrective RAG).",
  "One question whose answer sits in a specific section of a long PDF (for PageIndex).",
].forEach(t => body.push(bullet(t)));
body.push(spacer());
body.push(label("DELIVERY TIPS"));
[
  "Look at the audience, not the slide; the slide is for them.",
  "Let each demo answer appear before you talk over it; silence builds attention.",
  "When a demo fails, narrate it. A system failing live is the best illustration of its disadvantages.",
].forEach(t => body.push(bullet(t)));

// script
body.push(h1("The script"));
SLIDES.forEach(s => {
  body.push(h2(`Slide ${s.n}  ·  ${s.title}`), label(s.time));
  s.say.forEach(t => body.push(p(t)));
  if (s.demo) { body.push(callout("LIVE DEMO", s.demo)); body.push(spacer()); }
  if (s.after) body.push(p(s.after));
  if (s.next) body.push(transition(s.next));
});

// Q&A
body.push(h1("Prepared answers for Q&A"));
body.push(p("Likely questions, with short answers you can give in under a minute each."));
QA.forEach(([q, a]) => {
  body.push(new Paragraph({ keepNext: true, spacing: { before: 160, after: 60 }, children: [new TextRun({ text: q, bold: true, color: PURPLE, size: 23 })] }));
  body.push(p(a));
});

const doc = new Document({
  creator: "GWC DATA.AI",
  title: "Retrieval-Augmented Generation: speaker script",
  styles: {
    default: { document: { run: { font: "Calibri", size: 23, color: INK } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", next: "Normal", run: { font: "Century Gothic", size: 56, bold: true, color: INK }, paragraph: { spacing: { after: 160 } } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: "Century Gothic", size: 36, bold: true, color: PURPLE }, paragraph: { spacing: { before: 0, after: 240 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: "Century Gothic", size: 28, bold: true, color: INK }, paragraph: { spacing: { before: 360, after: 60 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 400, hanging: 260 } }, run: { color: CORAL } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT,
      children: [new TextRun({ text: "RAG presentation  ·  Speaker script", size: 17, color: MUTED })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT,
      children: [new TextRun({ children: [PageNumber.CURRENT], size: 17, color: MUTED })] })] }) },
    children: body,
  }],
});

Packer.toBuffer(doc).then(buf => { fs.writeFileSync(OUT, buf); console.log("wrote", OUT); });

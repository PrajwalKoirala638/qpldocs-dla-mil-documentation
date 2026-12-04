# 📚 QPL Docs: DLA Qualified Products List Documentation

> **A free, organized, ready-to-use collection of Qualified Products List (QPL) reports from the Defense Logistics Agency (DLA), shared so that everyone can learn from them.** 🌍

Welcome! 👋 Whether you are a student, a teacher, a librarian, a small-business owner, a researcher, an engineer, a software developer, an AI hobbyist, or simply a curious beginner, these documents are here for **you**. Take them, study them, teach with them, build with them, and share what you make with your community. 💙

This README is intentionally long and friendly. It is meant to be a **guide, a lesson plan library, and an idea book** all in one. You do not need to read it from top to bottom. Use the table of contents to jump to whatever helps you most. 🧭

---

## 🧭 Table of Contents

1. [🤔 What is this?](#-what-is-this)
2. [📦 What's inside?](#-whats-inside)
3. [📁 How the files are organized and named](#-how-the-files-are-organized-and-named)
4. [🔤 Key terms in plain language](#-key-terms-in-plain-language)
5. [🧬 Understanding the data](#-understanding-the-data)
6. [🔍 Worked examples from real records](#-worked-examples-from-real-records)
7. [🌟 Benefits of having these docs](#-benefits-of-having-these-docs)
8. [🎓 Who can use these docs?](#-who-can-use-these-docs)
9. [🏫 Using these docs in schools](#-using-these-docs-in-schools)
10. [📚 Using these docs at universities and colleges](#-using-these-docs-at-universities-and-colleges)
11. [🎒 Using these docs for education and training](#-using-these-docs-for-education-and-training)
12. [🤖 Using these docs for AI development](#-using-these-docs-for-ai-development)
13. [💡 20 ways to use these docs](#-20-ways-to-use-these-docs)
14. [🔧 Hands-on tutorials](#-hands-on-tutorials)
15. [🏠 Community workshop kit](#-community-workshop-kit)
16. [🏆 Hackathon and challenge kit](#-hackathon-and-challenge-kit)
17. [🧗 Project ideas by level](#-project-ideas-by-level)
18. [📖 Case studies](#-case-studies)
19. [🧠 Discussion questions and mini quiz](#-discussion-questions-and-mini-quiz)
20. [📅 Self-study plans](#-self-study-plans)
21. [🚀 Getting started](#-getting-started)
22. [🔄 Keeping the docs fresh](#-keeping-the-docs-fresh)
23. [❓ Frequently asked questions](#-frequently-asked-questions)
24. [🩺 Troubleshooting](#-troubleshooting)
25. [🌱 Using these docs responsibly](#-using-these-docs-responsibly)
26. [♿ Accessibility and inclusion](#-accessibility-and-inclusion)
27. [📎 How to cite this collection](#-how-to-cite-this-collection)
28. [🤝 Contributing](#-contributing)
29. [🔮 Roadmap and ideas for the future](#-roadmap-and-ideas-for-the-future)
30. [📜 License and disclaimer](#-license-and-disclaimer)

---

## 🤔 What is this?

The **Qualified Products List (QPL)** is a public record of products that have been tested and approved against military specifications. In plain words, it answers a very practical question:

> _"Which products, and which suppliers, have already passed the test?"_ ✅

Imagine a school that needs to buy safety equipment. It could check every product one by one, or it could consult a trusted list of products that an independent process has already examined. A QPL works in a similar spirit: instead of every buyer testing every product from scratch, a product is examined against a written specification, and if it passes, it is listed. Buyers can then look at the list and know which products and suppliers have already been qualified.

The official source of this information is the **DLA QPL website**: **https://qpldocs.dla.mil/**

That website is full of useful material, but using it means opening pages, choosing reports, typing in numbers, waiting for reports to appear, and exporting them one at a time. This repository does that work once and keeps the results together in one place, so **you do not have to repeat it**. 🎁

### 🎯 The goals of this project

- 🌍 **Make the information easier to reach**, especially for people who are learning or who have limited time.
- 📚 **Make it easier to teach with**, by providing real, organized, downloadable examples.
- 🤖 **Make it easier to build with**, by providing clean files that tools and programs can read.
- 🏘️ **Make it easier to share**, so that schools, libraries, clubs, and communities can all benefit without duplicating effort.
- 🕰️ **Make it easier to look back**, by keeping dated copies so changes can be studied over time.

---

## 📦 What's inside?

This repository holds reports collected from the official DLA QPL website, stored in **two easy formats**:

| Format               | Best for                                                                                             |
| -------------------- | ---------------------------------------------------------------------------------------------------- |
| 📊 **Excel (.xlsx)** | Sorting, filtering, charts, formulas, data analysis, databases, and AI or data science projects      |
| 📄 **PDF (.pdf)**    | Reading, printing, sharing, classroom handouts, and keeping a faithful copy of how the report looked |

### 📋 The Published QPL report

This is the "big picture" report. It lists the published QPL records, with details such as:

- 🏢 the **organization** responsible,
- 🔢 a **QA** code,
- 🆔 the **QPL number** (for example, `QPL-6529`),
- 📅 the **date published**,
- 📘 the **governing specification** (the written standard the products are tested against),
- 🏷️ and the **title** that describes what kind of product it is.

When this collection was last gathered, the report showed **697 records** in total. That number can change as the official list changes, so always check the file date.

### 🏭 Suppliers by QPL Number reports

For each QPL number in the Published QPL report, there is a matching **Suppliers by QPL Number** report. This report shows the suppliers listed under that QPL number. If the Published QPL report is the table of contents, the supplier reports are the chapters. 📖

Together, the two kinds of reports let you move from the question _"What kinds of products are on the list?"_ to the question _"Who supplies them?"_

### 🗓️ Dated files

Every file name ends with the date it was collected. For example:

```text
Suppliers_by_QPL_Number_Report_QPL-6529_2026-11-30.pdf
```

That means you always know how fresh your copy is, and you can compare copies collected on different dates. 🕰️

---

## 📁 How the files are organized and named

All reports live in the **`downloads/`** folder. 📁

```text
qpldocs-dla-mil-documentation/
│
├── README.md          ← you are here 👋
├── LICENSE            ← MIT License (free to use and share)
├── main.py            ← the small helper that collects fresh copies
├── upload.sh          ← a helper script for the project
└── downloads/         ← the reports themselves 📚
    ├── (Published QPL report as .xlsx and .pdf)
    └── (one Suppliers by QPL Number report per QPL number, as .xlsx and .pdf)
```

### 🏷️ The file naming pattern

File names follow a predictable pattern so that you can sort them, search them, and process them automatically:

```text
<Report name>_<QPL number, when the report is for one QPL>_<date collected>.<extension>
```

A few examples of what that looks like:

| Example file name                                         | What it is                                                               |
| --------------------------------------------------------- | ------------------------------------------------------------------------ |
| `Published_QPL_2026-11-30.xlsx`                           | The Published QPL report as a spreadsheet, collected on 30 November 2026 |
| `Published_QPL_2026-11-30.pdf`                            | The same report as a PDF                                                 |
| `Suppliers_by_QPL_Number_Report_QPL-6529_2026-11-30.xlsx` | The supplier list for QPL-6529 as a spreadsheet                          |
| `Suppliers_by_QPL_Number_Report_QPL-6529_2026-11-30.pdf`  | The same supplier list as a PDF                                          |

### 💡 Tips for finding what you need

- 🔎 **Search by QPL number.** Type `QPL-6529` into your file explorer's search box to find every file for that QPL number.
- 📅 **Search by date.** Type `2026-11-30` to see everything collected on that day.
- 📊 **Search by format.** Filter by extension (`.xlsx` or `.pdf`) depending on what you want to do.
- 🧭 **Sort by name.** Because of the naming pattern, sorting alphabetically groups the reports of the same kind together.

---

## 🔤 Key terms in plain language

A short, friendly glossary so that nobody feels lost. 🧑‍🤝‍🧑

| Term                        | Plain-language meaning                                                                                                              |
| --------------------------- | ----------------------------------------------------------------------------------------------------------------------------------- |
| **DLA**                     | The Defense Logistics Agency, a U.S. government organization that helps supply and support many kinds of items                      |
| **QPL**                     | Qualified Products List: a list of products that have been tested and approved against a specification                              |
| **QPL number**              | The identifier of one list, such as `QPL-6529`. Each QPL number is tied to a specification and a kind of product                    |
| **Specification (spec)**    | A written document that describes what a product must be, do, and pass. Think of it as the "rules of the test" 📏                   |
| **Governing specification** | The specific specification that a given QPL is based on                                                                             |
| **Qualification**           | The process of testing and approving a product against a specification                                                              |
| **Supplier**                | A company that makes or provides a listed product                                                                                   |
| **Published**               | Made available in the official list. The "date published" tells you when the record was published                                   |
| **Revision letter**         | A letter at the end of a specification name (like the `C` in `MIL-C-6529C`) that shows which version of the specification it is     |
| **Amendment or notice**     | An update to a specification. In the records you will see references such as `(2)` or `NOT 3`, which point to amendments or notices |
| **Procurement**             | The process of buying goods or services 🛒                                                                                          |
| **Supply chain**            | The network of companies and steps that gets a product from raw materials to the buyer 🚚                                           |
| **Quality assurance (QA)**  | The activities that make sure a product meets its requirements ✅                                                                   |
| **Dataset**                 | A collection of organized information that can be studied, searched, or used to train tools 🧠                                      |
| **Snapshot**                | A copy of information as it was on a particular date, like a photograph 📸                                                          |

> 📝 **A note on codes:** Some columns, such as the organization and QA codes, use short codes. The official website is the best place to confirm exactly what each code stands for.

### 📘 More terms for curious minds

| Term                     | Plain-language meaning                                                                              |
| ------------------------ | --------------------------------------------------------------------------------------------------- |
| **Abbreviation**         | A shortened form of a word or phrase, such as `QPL` for Qualified Products List ✂️                  |
| **Acronym**              | An abbreviation made from the first letters of several words and pronounced as a word or as letters |
| **Archive**              | A place where records are stored safely for the future 🗄️                                           |
| **Audit**                | A careful check to see whether rules and records match                                              |
| **Batch**                | A group of items made or handled together                                                           |
| **Benchmark**            | A standard test used to compare tools or methods fairly 📏                                          |
| **Catalog**              | An organized list of items with descriptions                                                        |
| **Classification**       | Sorting things into groups or categories 🗂️                                                         |
| **Compliance**           | Following rules, standards, or laws                                                                 |
| **Dashboard**            | A single screen that shows charts and key numbers at a glance 📊                                    |
| **Data cleaning**        | Fixing or removing mistakes, extra spaces, and duplicates in data 🧹                                |
| **Data dictionary**      | A document that explains what each column in a dataset means                                        |
| **Deduplication**        | Finding and removing repeated entries                                                               |
| **Document AI**          | Tools that read and understand documents such as PDFs                                               |
| **Embedding**            | A way of turning text into numbers so that similar meanings sit close together 🧠                   |
| **Entity**               | A thing that can be named, such as a company, a product, or a number                                |
| **Extraction**           | Pulling specific pieces of information out of a larger document                                     |
| **Filter**               | A tool that shows only the rows that match your rule 🔽                                             |
| **Ground truth**         | The trusted, checked answer you compare your results against ✅                                     |
| **Identifier**           | A unique name or number for one thing, like a QPL number                                            |
| **Metadata**             | Information about information, such as who made a file and when 🏷️                                  |
| **Normalization**        | Making data consistent, for example writing all dates the same way                                  |
| **OCR**                  | Optical character recognition: turning pictures of text into real text 👁️                           |
| **Pivot table**          | A spreadsheet tool that summarizes data by groups                                                   |
| **Precision and recall** | Two scores that tell you how many of your answers were right and how many right answers you found   |
| **Primary source**       | The original, official place where information comes from                                           |
| **Provenance**           | The history of where information came from and how it changed                                       |
| **Reproducible**         | Documented so well that someone else can repeat your work and get the same result 🔁                |
| **Retrieval**            | Finding the right pieces of information to answer a question                                        |
| **Schema**               | The structure of a database or table: its columns and how they connect                              |
| **Traceability**         | Being able to follow an item or a fact back to its origin 🧵                                        |
| **Validation**           | Checking that something is correct or meets the rules                                               |
| **Version control**      | A system, such as Git, that keeps a history of changes to files 🌿                                  |

---

## 🧬 Understanding the data

You do not need any special background to read these reports. This section explains what each column means and how to read the names and numbers you will see. 🧑‍🏫

### 📑 The columns of the Published QPL report

| Column             | What it tells you                                            | Example                                 |
| ------------------ | ------------------------------------------------------------ | --------------------------------------- |
| **Org**            | A short code for the organization associated with the record | `AF`                                    |
| **QA**             | A short code in the QA column of the report                  | `11`                                    |
| **QPL Number**     | The identifier of the list                                   | `QPL-6529`                              |
| **Date Published** | The date the record was published                            | `01/28/2026`                            |
| **Governing Spec** | The specification that the QPL is based on                   | `MIL-C-6529C(2) NOT 3`                  |
| **Title**          | A description of the kind of product                         | `Corrosion Preventive, Aircraft Engine` |

> 🧠 **Reading tip:** The report is _wide_ and _repetitive by design_. Each row is one QPL record, and the columns always appear in the same order. That makes it easy for spreadsheets and programs to read.

### 🆔 How to read a QPL number

A QPL number looks like `QPL-6529`. The part after the dash is a number that identifies the list. Often (though not always) that number matches the number inside the governing specification's name. For example:

- `QPL-6529` goes with a specification named `MIL-C-6529C...`
- `QPL-25161` goes with `MIL-PRF-25161D`
- `QPL-83054` goes with `MIL-DTL-83054C...`

Seeing this pattern is a handy trick: **the specification number and the QPL number often match**, which helps you find your way around quickly. 🧭

### 📘 How to read a specification name

Specification names carry a lot of information in a few characters. Take `MIL-PRF-25161D`:

| Part    | Meaning                                                                                                                     |
| ------- | --------------------------------------------------------------------------------------------------------------------------- |
| `MIL`   | A military specification                                                                                                    |
| `PRF`   | Usually indicates a **performance** specification, which describes what a product must achieve                              |
| `25161` | The specification's number                                                                                                  |
| `D`     | The **revision letter**. `A` is the first version, `B` the second, and so on. A `D` means it has been revised several times |

Other prefixes you will see include:

- 🧱 **`MIL-DTL-`**: usually a **detail** specification, which describes a product in more specific terms.
- 🕰️ **Older formats** such as `MIL-C-`, `MIL-R-`, and `MIL-V-`, where a single letter sits between the dashes. These come from an older naming style.

Extra pieces you may see after the name:

- `(2)`: usually points to an **amendment number**, meaning the specification has been updated.
- `NOT 3`: appears to refer to a **notice** (number 3) connected to the specification.

> 🙋 **Not sure?** If a code or abbreviation is unclear, check the official site, https://qpldocs.dla.mil/, or ask your teacher, trainer, or colleague. Learning to look things up is part of the skill. 🔎

### 🏭 What does a Suppliers by QPL Number report contain?

The supplier report is a list of the suppliers connected to one QPL number. It is the bridge between a _kind of product_ and the _companies_ that make it. Use it when you want to know:

- 🏢 Which companies appear under a given QPL?
- 📍 What can you learn about each listed supplier from the information on the report?
- 🔁 Do any suppliers appear under several different QPL numbers?

### ⚠️ What the data does not tell you

Being honest about limits is part of being a good researcher. 🧑‍🔬 These reports:

- ❌ are **not** a guarantee that a product is right for your purpose,
- ❌ are **not** a substitute for the official website, which is the source of truth,
- ❌ are **snapshots**: the official list may have changed since the date in the file name,
- ❌ do **not** replace professional advice for procurement, safety, or compliance decisions.

---

## 🔍 Worked examples from real records

Here are real rows from the Published QPL report, collected on **30 November 2026**. Reading them slowly is a great first exercise for any class or study group. 📖

| Org | QA  | QPL Number | Date Published | Governing Spec       | Title                                                     |
| --- | --- | ---------- | -------------- | -------------------- | --------------------------------------------------------- |
| AF  | 11  | QPL-6529   | 01/28/2026     | MIL-C-6529C(2) NOT 3 | Corrosion Preventive, Aircraft Engine                     |
| AF  | 11  | QPL-6645   | 11/17/2026     | MIL-DTL-6645K        | Parachutes, Personnel, General Specification for          |
| AF  | 11  | QPL-8236   | 06/23/2025     | MIL-R-8236F NOT 1    | Reel, Shoulder Harness, Inertia Lock                      |
| AF  | 11  | QPL-25161  | 05/07/2025     | MIL-PRF-25161D       | Nozzle, Probe, Aerial Refueling, Type MA-2                |
| AF  | 11  | QPL-27260  | 08/27/2026     | MIL-PRF-27260D NOT 1 | Tie Down, Cargo, Aircraft, CGU-1/B                        |
| AF  | 11  | QPL-27296  | 11/18/2026     | MIL-V-27296C NOT 3   | Valve, Oxygen Mask, Combination Inhalation and Exhalation |
| AF  | 11  | QPL-38271  | 06/29/2026     | MIL-DTL-38271C NOT 1 | Connector, Oxygen Mask to Regulator CRU-60/P              |
| AF  | 11  | QPL-83054  | 11/18/2026     | MIL-DTL-83054C NOT 1 | Baffle and Inerting Material, Aircraft Fuel Tank          |
| AF  | 11  | QPL-83406  | 11/19/2026     | MIL-DTL-83406E       | Anti-G Garment, Cutaway, CSU-13B/P                        |

### 🧑‍🏫 Guided reading exercise

Try these questions with a partner, a class, or on your own:

1. 🔢 **Pattern spotting.** Look at the QPL numbers and the specification numbers. Which ones match? Is there any row where they do not?
2. 🔤 **Decode a name.** Pick `MIL-PRF-25161D`. What do the parts `MIL`, `PRF`, `25161`, and `D` mean? Compare your answer with the table in the previous section.
3. 🕰️ **Old versus new.** Which rows use the older single-letter style (for example `MIL-R-8236F`)? Which use `PRF` or `DTL`? What might that tell you about when the specifications were first written?
4. 📅 **Dates.** Which record was published most recently? Which was published earliest? Does "published" mean the same as "first created"? (Hint: think about revisions.)
5. 🏷️ **Titles.** The titles list the main item first and then describe it in more detail, separated by commas. Rewrite two titles as normal sentences. For example: _"A corrosion preventive for aircraft engines."_
6. 🧩 **Categories.** Sort the nine rows into groups of your choice (for example, "things you wear," "things that connect," "things that protect"). Explain your groups.
7. 🧠 **Why a list?** Why might it be useful to keep a list of products that have already passed a test instead of testing every product every time?
8. 🔎 **Next step.** Choose one QPL number and open its Suppliers by QPL Number report. What new information do you learn?

### 📊 A tiny spreadsheet challenge

Copy the nine rows above into a new spreadsheet and try the following:

- Sort by **Date Published**, newest first.
- Add a column named **Year** and fill it with the year of each publication date.
- Count how many records were published in 2026 and how many in 2025.
- Add a column named **Spec Style** and mark each row as `Older style`, `PRF`, or `DTL`.
- Make a simple bar chart of how many rows fall into each style.

You have just done real data analysis. 🎉

---

## 🌟 Benefits of having these docs

Here is a detailed look at _why_ having this collection in one place matters. 💎

### 💸 1. Free and open for everyone

There are no accounts, no fees, and no gatekeeping. Anyone with an internet connection can download and use the files. That includes students who cannot afford paid resources, teachers with tiny budgets, and community groups that run on volunteers. 🌐

### ⏱️ 2. Saves a huge amount of time

Producing these files by hand means visiting the website, choosing a report, entering a number, generating the report, exporting it, and repeating the whole process for every QPL number. With hundreds of records, that is a very large number of clicks. Having the results ready to download turns days of repetitive work into minutes. ⚡

### 🧩 3. Two formats, one source

The same report is available as a spreadsheet and as a PDF. Use the spreadsheet when you want to **analyze**, and use the PDF when you want to **read, print, or share**. You do not have to convert anything yourself. 🛠️

### 📴 4. Works offline

Download once and use anywhere: in a classroom without reliable Wi-Fi, on a long journey, in a workshop, or in a place where internet access is expensive. 🚆

### 🔍 5. Easy to search

Use your computer's search (`Ctrl+F` or `Cmd+F`), spreadsheet filters, or your own search tools to find a specification, a supplier, or a product type in seconds. Searching a local file is usually faster and friendlier than clicking through web pages. 🔎

### 🗂️ 6. Organized and consistent

Predictable file names and the same layout every time make the files easy to sort, compare, and automate. If you write a small program or a spreadsheet macro for one file, it will work for all the others. 🧹

### 🕰️ 7. A growing history

Because every file carries a date, collecting them over time lets you see **what changed** between one date and another: new records, updated dates, or removed entries. History is valuable, and websites do not always keep it for you. 📈

### 🤖 8. Machine-friendly

The spreadsheet files hold clean, tabular data. The PDF files hold the same information in a different layout. That combination is a gift for data science, search tools, text extraction, and AI projects. 🧠

### 🏘️ 9. Good for communities

Local businesses, schools, libraries, makerspaces, and training centers can all use the same material without each one having to collect it separately. Shared effort means less duplication and more time for learning and building. 🤲

### 🎓 10. Real-world learning material

Real data is more interesting than made-up examples. Students get to work with genuine records, genuine specification names, and genuine product titles, which builds confidence for real jobs. 🌱

### 🧭 11. A map of a complicated world

The world of specifications, qualification, and suppliers can look intimidating from the outside. A tidy, searchable collection works like a map. You can see the whole landscape and then zoom in on the part that interests you. 🗺️

### 🛡️ 12. A backup you control

Websites change, move, or go offline. Having your own copy means your class, project, or research does not suddenly break. 💾

### 🧪 13. A safe sandbox for practice

Because the data is public and the files are read-only copies, you can experiment freely: sort, delete, rearrange, and make mistakes. The originals are always safe in the repository. 🧸

### 🌍 14. Levels the playing field

Large organizations often have staff who gather and organize this kind of information. Individuals and small groups usually do not. Sharing organized copies gives everyone a fairer start. ⚖️

### 💚 15. Open source spirit

The project is released under the MIT License, so you are free to learn from it, adapt it, and build on it. When people share what they build, everyone benefits. 🌿

---

## 🎓 Who can use these docs?

**Anyone.** 🌈 Here is a quick overview, and the following sections go into detail for each group.

| Who you are                        | How these docs can help you                                                            |
| ---------------------------------- | -------------------------------------------------------------------------------------- |
| 🧒 **School student**              | Practice reading technical information, learn how products are tested, explore careers |
| 🧑‍🏫 **Teacher**                     | Real classroom examples, ready-made handouts, spreadsheet exercises                    |
| 🎓 **University student**          | Case studies, datasets for coursework, research and capstone projects                  |
| 🧑‍🔬 **Researcher**                  | A structured, dated dataset about specifications and suppliers                         |
| 🧑‍💼 **Trainer or HR professional**  | Onboarding and upskilling material for procurement and quality teams                   |
| 🏭 **Small-business owner**        | A starting point for researching qualified products and suppliers                      |
| 🧑‍💻 **Developer or data scientist** | Clean files for dashboards, databases, search tools, and AI experiments                |
| 📚 **Librarian or archivist**      | Dated snapshots that can be preserved and shared                                       |
| 🏘️ **Community organizer**         | Material for workshops, clubs, and career events                                       |
| 🌱 **Curious learner**             | A fascinating window into how large organizations decide what to trust                 |

---

## 🏫 Using these docs in schools

You do not need to teach defense procurement to benefit from these files. The _skills_ they build are the valuable part: **reading technical text, spotting patterns, organizing data, asking good questions, and checking sources.** 🧠

### 🎯 What students can learn

- 🔤 **Technical literacy.** Reading specification names, abbreviations, and product titles.
- 📊 **Data skills.** Sorting, filtering, counting, and charting real data.
- 🔎 **Research habits.** Using a primary source, noting the date, and verifying facts.
- 🧩 **Critical thinking.** Asking why a list like this exists and what it can and cannot tell you.
- 🧑‍🔧 **Career awareness.** Seeing the many kinds of jobs behind a single product: engineers, testers, inspectors, buyers, and logistics planners.

### 🧪 Six ready-to-use lesson ideas

Each idea below is designed to be flexible. Shorten it, extend it, or adapt it to the age and level of your students.

#### 📘 Lesson 1: What does "approved" mean? (30 to 45 minutes)

- 🎯 **Goal:** Understand why lists of approved products exist.
- 🧰 **Materials:** The first nine rows of the Published QPL report (see the worked examples above), a projector or printed handouts.
- 🪜 **Steps:**
  1. Ask the class: _"If you had to choose a helmet, how would you know it is safe?"_ Collect answers.
  2. Introduce the idea that a trusted group can test products against written rules and publish a list.
  3. Show the worked examples. Ask students to guess what each product is for from its title.
  4. Discuss: _"What are the advantages of a list of products that have already passed a test?"_
- ✅ **Check for understanding:** Students write two sentences explaining what a Qualified Products List is, in their own words.

#### 📗 Lesson 2: Decoding names (45 minutes)

- 🎯 **Goal:** Practice reading structured codes.
- 🪜 **Steps:**
  1. Write `MIL-PRF-25161D` on the board and break it into parts together.
  2. Give pairs three other specification names and ask them to identify the number, the revision letter, and any extras.
  3. Run a quick "decoder race" where each pair explains one code to the class.
- 🌟 **Extension:** Students invent a naming system for their own school clubs (for example, `CLUB-ROBOTICS-07B`) and explain what each part means.

#### 📙 Lesson 3: Spreadsheet detectives (60 minutes)

- 🎯 **Goal:** Learn sorting, filtering, and simple charts.
- 🧰 **Materials:** The Published QPL spreadsheet (or a trimmed copy with 50 to 100 rows).
- 🪜 **Steps:**
  1. Show how to sort by date and by title.
  2. Teach filtering: show only records published in a given year.
  3. Ask a question for the class to answer, such as _"How many records were published in 2026?"_
  4. Students create a chart and write one sentence that explains it.
- ✅ **Check for understanding:** Each student explains one thing the chart shows and one thing it does **not** show.

#### 📕 Lesson 4: From product to company (45 minutes)

- 🎯 **Goal:** Understand the link between a kind of product and its suppliers.
- 🧰 **Materials:** One Published QPL row and its matching Suppliers by QPL Number report (PDF).
- 🪜 **Steps:**
  1. Choose a QPL number and display its supplier report.
  2. Ask: _"What new information do we learn from the supplier report?"_
  3. Discuss why it might be risky to depend on a single supplier. 🧠
- 🌟 **Extension:** Students draw a simple diagram showing a product, a specification, and its suppliers.

#### 📓 Lesson 5: Dates and change (45 minutes)

- 🎯 **Goal:** Understand that information changes and that dated copies matter.
- 🪜 **Steps:**
  1. Show two copies of the same report from different dates (once more than one date is available).
  2. Ask students to find what is the same and what is different.
  3. Discuss why it is important to always note the date of the information you use.
- ✅ **Check for understanding:** Students write a "date note" they would add to any report they create.

#### 📔 Lesson 6: Careers behind the list (45 minutes)

- 🎯 **Goal:** Explore jobs connected to testing and supply.
- 🪜 **Steps:**
  1. Pick three product titles from the worked examples.
  2. For each one, brainstorm the people who might design it, test it, manufacture it, inspect it, ship it, and buy it.
  3. Students choose one job and write a short "day in the life" description.
- 🌟 **Extension:** Invite a local engineer, technician, or buyer to talk to the class.

### 🏫 Ideas by school subject

| Subject                           | Idea                                                                 |
| --------------------------------- | -------------------------------------------------------------------- |
| 💻 **Computer science / IT**      | Load the spreadsheet into a simple program and count records by year |
| 🔢 **Math**                       | Percentages, averages, and bar charts using counts from the data     |
| 🔬 **Science**                    | Discuss testing, standards, and why repeatable tests matter          |
| 🗣️ **English / literacy**         | Rewrite technical titles as plain sentences; practice summarizing    |
| 🧑‍🔧 **Technology and engineering** | Explore how specifications guide design and manufacturing            |
| 💼 **Business and economics**     | Supply chains, suppliers, and why buyers trust lists                 |
| 🌍 **Social studies**             | How large organizations make decisions and keep public records       |
| 🎨 **Art and design**             | Create posters or infographics that explain what a QPL is            |
| 🛠️ **Vocational programs**        | Practice finding the right specification for a given product         |

### 🧒 Tips for younger students

- Use **only a handful of rows** at a time so the information feels manageable.
- Focus on **patterns and sorting**, not on technical meaning.
- Turn the product titles into **guessing games**: _"What do you think a 'Tie Down, Cargo, Aircraft' is used for?"_
- Celebrate curiosity. Questions like _"Why are there so many numbers?"_ are the start of real inquiry. 🌟

---

## 📚 Using these docs at universities and colleges

At the university level, the same files can become **case studies, datasets, and research material.** 🔬

### 📚 Course-by-course ideas

#### 📦 Supply chain management and logistics

- **Assignment idea:** _Supplier concentration analysis._ For a chosen set of QPL numbers, use the supplier reports to count how many suppliers appear under each. Which product areas depend on very few suppliers? What risks does that create?
- **Discussion prompts:** How does a qualified products list change a buyer's options? What are the benefits and drawbacks of limiting purchases to qualified sources?
- **Skills practiced:** data cleaning, counting, risk reasoning, written recommendations.

#### 🛒 Procurement and purchasing

- **Assignment idea:** _Specification-to-source mapping._ Choose three product titles and trace them from specification to QPL number to suppliers. Write a short memo describing how a buyer could use this information.
- **Skills practiced:** reading specifications, supplier research, professional writing.

#### ⚙️ Industrial, manufacturing, and quality engineering

- **Assignment idea:** _Why standards exist._ Pick a specification and describe, in your own words, what problem a performance specification solves compared with a design specification.
- **Skills practiced:** standards literacy, quality concepts, technical communication.

#### ✈️ Aerospace and mechanical engineering

- **Assignment idea:** _Product families._ Many titles in the data refer to aircraft-related items. Group the records into families (fuel systems, personal equipment, cargo handling, and so on) and describe what they have in common.
- **Skills practiced:** classification, engineering vocabulary, systems thinking.

#### 📈 Data science and statistics

- **Assignment idea:** _Exploratory data analysis._ Load the Published QPL spreadsheet, clean it, and answer ten questions about it (counts by year, most common title words, and so on).
- **Skills practiced:** data cleaning, visualization, reproducible notebooks, honest reporting of limitations.

#### 🗄️ Databases and information systems

- **Assignment idea:** _Model it._ Design a relational schema with tables for QPLs and suppliers, load the spreadsheet data, and write queries that answer practical questions.
- **Skills practiced:** entity-relationship modeling, normalization, SQL.

#### 🧠 Natural language processing and machine learning

- **Assignment idea:** _Title classification._ Use the title text to group records into categories, then evaluate how well your grouping matches human-labelled categories.
- **Skills practiced:** text preprocessing, feature extraction, evaluation, error analysis.

#### 🏛️ Public administration and policy

- **Assignment idea:** _Transparency and public records._ Discuss how publishing a list like this supports accountability, and where the limits of transparency lie.
- **Skills practiced:** policy analysis, critical reading, ethical reasoning.

#### 📊 Business analytics

- **Assignment idea:** _Build a dashboard._ Create an interactive dashboard that lets a manager explore records by year and by product category.
- **Skills practiced:** BI tools, storytelling with data, user-centered design.

#### 📚 Library and information science

- **Assignment idea:** _Preserve and describe._ Write metadata for the collection (title, creator, date, format, rights) and propose a preservation plan for dated snapshots.
- **Skills practiced:** metadata, archiving, information organization.

### 🔬 Research directions

If you are working on a thesis, paper, or capstone, here are some starting points:

- 🕰️ **Change over time.** What changes appear between snapshots collected on different dates?
- 📅 **Publication patterns.** Are there years or months with unusually many publications? What might explain them?
- 🧩 **Specification styles.** How does the mix of older-style and newer-style specification names look across the list?
- 🏭 **Supplier networks.** Which suppliers appear under many QPL numbers? Can you build a network graph of suppliers and QPLs?
- 🔤 **Language of titles.** Which words appear most often in product titles? What do they reveal about product categories?
- 🧮 **Coverage.** What proportion of records have supplier reports with many entries versus very few?

### 🎓 A sample semester project outline (12 weeks)

| Weeks   | Activity                                                                           |
| ------- | ---------------------------------------------------------------------------------- |
| 1 to 2  | Learn the background, read the README, explore the files, form a research question |
| 3 to 4  | Clean the spreadsheet data and document every cleaning step                        |
| 5 to 6  | Explore the data with counts, charts, and summaries                                |
| 7 to 8  | Combine the Published QPL data with supplier reports to answer a deeper question   |
| 9 to 10 | Draft findings, including honest limitations                                       |
| 11      | Peer review: swap reports and give kind, specific feedback 💬                      |
| 12      | Present the final project and share what you learned                               |

### 📝 A simple rubric you can adapt

| Criterion            | What excellent work looks like                      |
| -------------------- | --------------------------------------------------- |
| ❓ **Question**      | Clear, focused, and answerable with the data        |
| 🧹 **Data handling** | Every cleaning step is documented and justified     |
| 📊 **Analysis**      | Correct methods, clear charts, sensible conclusions |
| 🧠 **Limitations**   | Honest about what the data can and cannot show      |
| 🔗 **Sources**       | Dates and the official source are cited             |
| ✍️ **Communication** | Clear writing that a non-expert could follow        |

---

## 🎒 Using these docs for education and training

Training is about **building confidence with real material.** These documents give trainers and learners something genuine to work with, instead of invented examples. 🌟

### 🧑‍💼 Workforce and corporate training

- 🆕 **Onboarding new staff.** Give new procurement, quality, and compliance team members a gentle introduction to how qualified products and specifications are described.
- 🔄 **Cross-training.** Help colleagues from other departments (finance, operations, customer support) understand the language their purchasing and engineering teams use.
- 📏 **Standards awareness sessions.** Use real specification names to show how revision letters, amendments, and notices work.
- 🧪 **Scenario practice.** Create short "find the right record" exercises: _"A customer asks about a particular kind of valve. Which QPL number might apply, and who supplies it?"_

#### 🗓️ A sample 2-hour onboarding session

| Time         | Activity                                                                                |
| ------------ | --------------------------------------------------------------------------------------- |
| 0:00 to 0:15 | Welcome and the big question: _"What is a Qualified Products List and why do we care?"_ |
| 0:15 to 0:35 | Guided tour of the Published QPL report and its columns                                 |
| 0:35 to 1:00 | Hands-on: decode five specification names in pairs                                      |
| 1:00 to 1:10 | Break ☕                                                                                |
| 1:10 to 1:40 | Hands-on: find a QPL number and open its supplier report                                |
| 1:40 to 1:55 | Group discussion: where could this information help our daily work?                     |
| 1:55 to 2:00 | Wrap-up and feedback                                                                    |

### 🛠️ Vocational, technical, and apprenticeship programs

- 🔧 **Reading specifications with confidence.** Apprentices who can decode a specification name will find technical documents less intimidating.
- 🧰 **Matching products to specifications.** Create mini challenges: _"Given this product title, find the likely specification."_
- 🧑‍🏭 **Understanding why inspection matters.** Use the existence of qualified lists as a springboard to talk about inspection, testing, and traceability.
- 🏅 **Building a professional vocabulary.** Learners pick up real industry words in context.

### 🌱 Self-learners and career changers

You do not need a classroom to use this collection. A motivated learner can:

1. 📖 Read this README to understand the basics.
2. 🔍 Browse the Published QPL report and pick a product title that sounds interesting.
3. 🏭 Open the matching supplier report to see who is behind it.
4. 📝 Write a one-page summary: _What is this product, what specification governs it, and who supplies it?_
5. 🔁 Repeat with different products. After ten summaries, you will have a real portfolio of research notes.

Learners who want to move into procurement, supply chain, quality, or data roles can use those notes to practice interviews and show initiative. 💼

### 🏛️ Libraries, community centers, and makerspaces

- 📚 **Reference shelf.** Print a few supplier reports (PDF) and keep them as a reference collection.
- 💻 **Digital literacy sessions.** Teach spreadsheet skills using the Excel files.
- 🧑‍🔧 **Makerspace nights.** Invite makers and small manufacturers to explore which specifications relate to the kinds of things they build.
- 🧑‍🤝‍🧑 **Study groups.** Host a monthly "data club" where members choose a question and explore it together.

### 🎤 Webinars and conference workshops

The files are easy to share with an audience: provide the link, ask everyone to open the same report, and walk through it together. A shared, tidy example keeps everybody on the same page. 🧭

### 🧰 Ready-to-use training activities

| Activity                  | Time   | What happens                                                                       |
| ------------------------- | ------ | ---------------------------------------------------------------------------------- |
| 🔤 **Decoder race**       | 15 min | Teams decode specification names as fast as they can                               |
| 🕵️ **Record detective**   | 20 min | Teams answer clues such as "published in November 2026" or "title mentions oxygen" |
| 🏭 **Supplier spotlight** | 25 min | Teams research one QPL's suppliers and present three facts                         |
| 📊 **Chart in 10**        | 10 min | Teams build a chart from filtered data and explain it                              |
| 🧠 **Teach-back**         | 15 min | One learner explains a record to the group as if they were the teacher             |
| 🗂️ **Sorting game**       | 15 min | Teams group titles into categories and defend their choices                        |

---

## 🤖 Using these docs for AI development

If you build with data, models, or intelligent tools, this collection offers something unusually useful: **the same information in two different shapes**, with clear, repeated structure. 🧠

### 💎 Why this collection is interesting for AI work

- 🧱 **Structured and consistent.** The columns are always the same, which makes the data easy to parse.
- 🔁 **Same content, two formats.** The spreadsheet gives you clean "ground truth," while the PDF gives you a realistic document layout. That pairing is great for testing document understanding.
- 🏷️ **Rich in identifiers.** QPL numbers, specification names, and product titles are perfect for entity extraction and linking practice.
- 🗓️ **Dated snapshots.** You can study how information changes and test tools that detect differences.
- 🌍 **Public and shareable.** Because the information is public, it is easier to use in teaching, demonstrations, and open projects.

### 🧪 Ten AI project blueprints

Each blueprint below includes a goal, a basic approach, and a way to measure success.

#### 1. 💬 A question-answering assistant (retrieval-augmented generation)

- 🎯 **Goal:** Answer questions such as _"Which QPL covers aircraft fuel tank baffle materials?"_
- 🪜 **Approach:** Split the documents into small chunks, index them, retrieve the most relevant chunks for each question, and have a language model answer using only the retrieved text.
- 📏 **How to measure:** Write 50 questions with known answers from the spreadsheet and check how often your assistant gets them right and cites the correct record.
- ⚠️ **Watch out for:** Confident but wrong answers. Make the assistant say _"I could not find that"_ when the evidence is missing.

#### 2. 🏷️ Information extraction

- 🎯 **Goal:** Pull out QPL numbers, specification names, dates, and titles from the PDF files automatically.
- 🪜 **Approach:** Start with simple patterns, then try a trained model, and compare your results with the spreadsheet.
- 📏 **How to measure:** Precision and recall against the spreadsheet values, field by field.

#### 3. 📑 Table extraction from PDFs

- 🎯 **Goal:** Rebuild a table from a PDF so that it matches the spreadsheet.
- 🪜 **Approach:** Try several PDF tools or models, convert the output to rows and columns, and compare.
- 📏 **How to measure:** The share of cells that match exactly, plus a list of the kinds of errors you see (merged cells, split lines, missing characters).

#### 4. 🔎 Semantic search

- 🎯 **Goal:** Let users search with everyday words, such as _"oxygen mask parts,"_ and find the right records even when the exact words do not match.
- 🪜 **Approach:** Create embeddings for titles and specification names, store them, and rank by similarity.
- 📏 **How to measure:** Build a small set of searches with expected results and track how often the right record appears in the top 5.

#### 5. 🗂️ Automatic categorization

- 🎯 **Goal:** Group product titles into categories such as "personal equipment," "fuel systems," or "cargo handling."
- 🪜 **Approach:** Label a few dozen records by hand, then train or prompt a model to label the rest.
- 📏 **How to measure:** Accuracy against a held-out set of hand-labelled records, plus a review of the confusing cases.

#### 6. 🧬 Entity linking between reports

- 🎯 **Goal:** Link each QPL record to its supplier report and detect inconsistent or missing links.
- 🪜 **Approach:** Use the QPL number as a key, then check for records that have no matching supplier file.
- 📏 **How to measure:** The number of correct links, plus a list of unmatched items to review.

#### 7. 🔄 Change detection between snapshots

- 🎯 **Goal:** Automatically list which records were added, removed, or changed between two dates.
- 🪜 **Approach:** Compare spreadsheets by QPL number and report differences field by field.
- 📏 **How to measure:** Create a small test set with known changes and verify that your tool finds all of them and nothing extra.

#### 8. 🧠 Evaluating language models

- 🎯 **Goal:** Build a fair test of whether a model can read and reason about structured technical records.
- 🪜 **Approach:** Write multiple-choice and short-answer questions with answers you can verify from the spreadsheet.
- 📏 **How to measure:** Accuracy, plus an analysis of which question types are hardest.

#### 9. 🗣️ Plain-language explainers

- 🎯 **Goal:** Generate friendly explanations of technical titles for beginners.
- 🪜 **Approach:** Prompt a model to explain a title in one or two simple sentences, then have humans rate clarity and accuracy.
- 📏 **How to measure:** Human ratings for clarity and correctness, with a special check for invented details.

#### 10. 📊 Automatic dashboards and reports

- 🎯 **Goal:** Turn the data into charts and short written summaries without manual work.
- 🪜 **Approach:** Compute counts by year and category, create charts, and generate a summary that is checked against the numbers.
- 📏 **How to measure:** Check every figure in the summary against the data.

### 🧰 A simple recipe for a first AI experiment

1. 📥 Download the Published QPL spreadsheet.
2. 🧹 Clean it: remove empty rows, standardize dates, and trim extra spaces.
3. 🔢 Choose a small test set of ten records you understand well.
4. 🧪 Try your idea (search, question answering, extraction, or categorization) on those ten records.
5. 📏 Check the results by hand and write down what worked and what did not.
6. 🔁 Improve, then scale up to the full set.
7. 🗒️ Record your method and share it so others can learn from it. 💚

### ✅ Good practices for AI projects

- 🔗 **Always keep a link to the source record** so that users can verify the answer.
- 🗓️ **Show the date** of the data in every answer.
- 🛑 **Allow "I don't know."** A tool that admits uncertainty is more trustworthy than one that guesses.
- 🧪 **Test with real questions.** Ask people who are not on your team to try it and report where it breaks.
- 🧾 **Document your method** so your work can be reproduced.
- 🧑‍⚖️ **Do not present tool output as official guidance.** Remind users to confirm important details at https://qpldocs.dla.mil/.
- 🔐 **Respect the rules** that apply to your region, your organization, and any services you use.

---

## 💡 20 ways to use these docs

Each idea below includes **who it is for**, **what you do**, and **how to start**. Pick the ones that fit your life and your community. 🌈

---

### 1. 📖 Learn the basics of how products get approved

- 👥 **For:** Anyone who is curious.
- 📝 **What you do:** Read the glossary and the worked examples, then browse the Published QPL report and choose five products that interest you. Write a sentence about each.
- 🚀 **How to start:** Open `Published_QPL_<date>.pdf` and scroll through the first page. Pick the first product title that makes you wonder, "What is that?"

### 2. 🧑‍🏫 Teach a class with real records

- 👥 **For:** Teachers, tutors, and homeschooling families.
- 📝 **What you do:** Use the lesson ideas in this README as a starting point. Replace invented examples with real rows.
- 🚀 **How to start:** Print the worked-examples table and ask your students to guess what each product is for.

### 3. 🧮 Practice spreadsheet skills

- 👥 **For:** Students, office workers, and job seekers.
- 📝 **What you do:** Sort, filter, create pivot tables, and chart the data in the Excel file.
- 🚀 **How to start:** Open the Published QPL spreadsheet, freeze the header row, and try sorting by **Date Published**.

### 4. 🏭 Find suppliers for a product type

- 👥 **For:** Buyers, small-business owners, and students of procurement.
- 📝 **What you do:** Find a product title in the Published QPL report, note its QPL number, and open the matching supplier report.
- 🚀 **How to start:** Search the `downloads/` folder for the QPL number. Open the supplier PDF and read the list.

### 5. 🛒 Support small-business research

- 👥 **For:** Local business support groups, chambers of commerce, and entrepreneurs.
- 📝 **What you do:** Help a small manufacturer see which specifications relate to the products they make, and which suppliers are already listed.
- 🚀 **How to start:** Ask the business owner for three product keywords. Search the spreadsheet titles for those words and review the results together.

### 6. 🛠️ Train technicians and apprentices

- 👥 **For:** Vocational teachers and workplace trainers.
- 📝 **What you do:** Give learners a product title and ask them to find the governing specification. Then ask them to explain how to read its name.
- 🚀 **How to start:** Run the "decoder race" activity from the training section.

### 7. 🧑‍💼 Onboard new employees

- 👥 **For:** Procurement, quality, and compliance managers.
- 📝 **What you do:** Use the reports as a friendly, concrete introduction to the vocabulary of specifications and qualification.
- 🚀 **How to start:** Share the glossary, then schedule the 2-hour onboarding session from this README.

### 8. 📊 Build dashboards

- 👥 **For:** Analysts, students of business intelligence, and hobbyists.
- 📝 **What you do:** Load the spreadsheet into a dashboard tool and build charts for records by year, by specification style, or by keyword in the title.
- 🚀 **How to start:** Create a simple bar chart of the number of records published per year, then add a filter for title keywords.

### 9. 🗄️ Design a database

- 👥 **For:** Database students and self-taught developers.
- 📝 **What you do:** Create tables for QPLs and suppliers, import the data, and practice writing queries.
- 🚀 **How to start:** Create a table named `qpl` with columns for the six report fields, then import the spreadsheet.

### 10. 🧠 Train or evaluate AI tools

- 👥 **For:** Machine learning students and researchers.
- 📝 **What you do:** Use the data for information extraction, classification, or evaluation exercises. Keep a hand-checked test set.
- 🚀 **How to start:** Choose one blueprint from the AI section and run it on ten records first.

### 11. 💬 Create a question-and-answer assistant

- 👥 **For:** Developers and AI hobbyists.
- 📝 **What you do:** Build a small assistant that retrieves the right records and answers questions with a link back to the source file.
- 🚀 **How to start:** Index the titles and specification names, then ask the assistant ten questions you can verify.

### 12. 📑 Benchmark document-reading tools

- 👥 **For:** Document AI developers and OCR researchers.
- 📝 **What you do:** Compare how different tools read the PDF against the spreadsheet version of the same report, and measure the differences.
- 🚀 **How to start:** Extract the text from one PDF, split it into rows, and compare the first twenty rows with the spreadsheet.

### 13. 📈 Track changes over time

- 👥 **For:** Researchers, analysts, and curious minds.
- 📝 **What you do:** Compare the Published QPL spreadsheets from two different dates and list what was added, removed, or changed.
- 🚀 **How to start:** Once you have two dated copies, sort both by QPL number and compare them side by side.

### 14. 🔬 Write research papers and reports

- 👥 **For:** University students and academics.
- 📝 **What you do:** Study publication patterns, supplier concentration, or the language used in product titles.
- 🚀 **How to start:** Write one clear research question and list what columns you need to answer it.

### 15. ✅ Prepare for reviews and audits

- 👥 **For:** Quality and compliance professionals.
- 📝 **What you do:** Quickly check whether a given QPL number or supplier appears in the collected reports, then confirm at the official site.
- 🚀 **How to start:** Search the folder for the QPL number, note the date of your copy, and verify at https://qpldocs.dla.mil/.

### 16. 🏆 Run a hackathon or coding challenge

- 👥 **For:** Clubs, universities, and community tech groups.
- 📝 **What you do:** Challenge teams to build the most useful tool, visualization, or lesson from the data in a few hours.
- 🚀 **How to start:** Use the hackathon kit later in this README.

### 17. 🗃️ Preserve and archive public information

- 👥 **For:** Librarians, archivists, and digital preservation volunteers.
- 📝 **What you do:** Keep dated snapshots, describe them with good metadata, and store them in more than one place.
- 🚀 **How to start:** Write a short metadata record (title, source, date collected, formats, rights) for the collection.

### 18. ♿ Create accessible versions

- 👥 **For:** Accessibility advocates and educators.
- 📝 **What you do:** Turn the data into large-print handouts, plain-language summaries, or screen-reader-friendly documents.
- 🚀 **How to start:** Pick ten records and write a plain-language sentence for each title, then format them with large, clear text.

### 19. 🌏 Translate and explain

- 👥 **For:** Language learners, translators, and multilingual communities.
- 📝 **What you do:** Build a bilingual glossary of the terms and product titles so that more people can understand them.
- 🚀 **How to start:** Choose twenty common words from the titles and write translations and short explanations.

### 20. 🤝 Host a community workshop

- 👥 **For:** Community organizers, libraries, and career centers.
- 📝 **What you do:** Show local students, job seekers, and small manufacturers how to explore opportunities with these documents.
- 🚀 **How to start:** Use the community workshop kit in this README.

---

### 🧭 Which idea is right for me?

| If you want to...      | Try idea number      |
| ---------------------- | -------------------- |
| Learn something new    | 1, 3, 14             |
| Teach others           | 2, 6, 7, 20          |
| Build software or AI   | 8, 9, 10, 11, 12, 13 |
| Support local business | 4, 5, 15             |
| Help your community    | 16, 17, 18, 19, 20   |

---

## 🔧 Hands-on tutorials

These short tutorials show how to start working with the files. No special background is needed. 🧑‍💻

> 📝 **Before you start:** Report spreadsheets often have a few title rows above the real table (for example, a report title and a date). If your tool reads the wrong row as the header, simply tell it which row holds the column names, or delete the rows above them in a _copy_ of the file.

---

### 📊 Tutorial 1: Explore the Published QPL report in Excel or Google Sheets

**Time:** about 30 minutes. **Level:** beginner. 🌱

1. 📥 **Open the file.** Open `Published_QPL_<date>.xlsx` in Excel, LibreOffice Calc, or Google Sheets.
2. 🧊 **Freeze the header.** Make the row with the column names stay visible while you scroll (look for "Freeze panes" or "Freeze rows").
3. 🔽 **Turn on filters.** Add filters to the header row so each column gets a drop-down.
4. 🔤 **Filter by keyword.** Filter the **Title** column to show only titles that contain a word such as `Aircraft`. How many rows are left?
5. 📅 **Sort by date.** Sort by **Date Published**, newest first. What was published most recently?
6. 🗓️ **Add a Year column.** In a new column, extract the year from the date. Depending on your tool and how the date is stored, you might use a function that returns the year of a date, or take the last four characters of the date text.
7. 📊 **Count by year.** Create a pivot table (or use a counting formula) that shows how many records were published each year.
8. 📈 **Chart it.** Insert a column chart of records per year and give it a clear title and labels.
9. ✍️ **Write one sentence.** Under the chart, write one sentence describing what you see and one sentence about what the chart **cannot** tell you.

💡 **Challenge:** Create a new column that marks each record as `PRF`, `DTL`, or `Other` based on the **Governing Spec** text, then chart how many records fall into each group.

---

### 🔎 Tutorial 2: Follow a product from list to suppliers

**Time:** about 20 minutes. **Level:** beginner. 🌱

1. 🧭 Open the Published QPL spreadsheet and choose a product title that interests you.
2. 📝 Write down its **QPL number** and its **Governing Spec**.
3. 📁 In the `downloads/` folder, search for the QPL number.
4. 📄 Open the matching **Suppliers by QPL Number** PDF.
5. 👀 Write down: How many suppliers are listed? Do you recognize any of the names? What else does the report tell you?
6. 🧠 Answer in two sentences: _"What is this product, and who supplies it?"_

💡 **Challenge:** Repeat with three different products and compare the number of suppliers for each. What patterns do you notice?

---

### 🗄️ Tutorial 3: Turn the spreadsheet into a small database

**Time:** about 45 minutes. **Level:** intermediate. 🧑‍🎓

A database lets you ask precise questions. Here is the general idea, using standard SQL that works in most database systems.

1. 🧱 **Create a table** for the Published QPL records with one column for each field in the report (organization, QA, QPL number, date published, governing specification, title).
2. 📥 **Import the spreadsheet** (most database tools have an "import CSV" feature; export the spreadsheet as CSV first).
3. 🔎 **Try a few queries.**

```sql
-- How many records are there?
SELECT COUNT(*) FROM qpl;

-- Which records mention the word "Aircraft" in the title?
SELECT qpl_number, title
FROM qpl
WHERE title LIKE '%Aircraft%'
ORDER BY qpl_number;

-- How many records were published in each year?
SELECT SUBSTR(date_published, -4) AS publication_year, COUNT(*) AS record_count
FROM qpl
GROUP BY publication_year
ORDER BY publication_year;
```

4. 🏭 **Add a second table** for suppliers, with a column for the QPL number so that you can connect the two tables.
5. 🔗 **Try a join** that lists each QPL number next to its suppliers.

> 🧠 **Tip:** Dates in these reports may appear as text such as `01/28/2026`. If you want to sort or filter dates correctly in a database, convert them to your system's date format first.

💡 **Challenge:** Create a view called `records_2026` that shows only records published in 2026, then count how many there are.

---

### 🐍 Tutorial 4: A first look with a few lines of Python

**Time:** about 20 minutes. **Level:** intermediate. 🧑‍💻

If you like programming, a few lines are enough to start exploring.

```python
import pandas as pd

# Read the spreadsheet. If the real column names are not in the first row,
# tell pandas which row to use with the header=... option.
records = pd.read_excel("downloads/Published_QPL_2026-11-30.xlsx")

print(records.shape)      # how many rows and columns?
print(records.head())     # look at the first few rows
```

From here, you can count values, filter by keyword, group by year, and make charts. A good first goal is to answer three questions you care about, and write down how you got each answer. ✍️

---

### 🔄 Tutorial 5: Compare two snapshots

**Time:** about 30 minutes. **Level:** intermediate. 🧑‍🔬

Once you have Published QPL spreadsheets from two different dates, you can see what changed.

1. 📥 Open both spreadsheets and note their dates.
2. 🔢 In each, make sure the **QPL Number** column is clean (no extra spaces).
3. 🆕 **Find additions.** List QPL numbers that appear in the newer file but not the older one.
4. 🗑️ **Find removals.** List QPL numbers that appear in the older file but not the newer one.
5. 🔄 **Find changes.** For QPL numbers in both files, compare **Date Published** and **Governing Spec**. Which ones differ?
6. 📝 **Write a change summary** in plain language: _"Between date A and date B, N records were added, M were removed, and K were updated."_

💡 **Challenge:** Make the comparison repeatable by writing down each step so that a classmate could run it without asking you any questions.

---

### 🧹 Tutorial 6: Cleaning checklist

Good data work is mostly careful cleaning. Use this checklist before you analyze anything. ✅

- [ ] Work on a **copy**, never the original.
- [ ] Note the **date in the file name** and write it in your notes.
- [ ] Remove blank rows and any repeated header rows.
- [ ] Trim extra spaces at the start and end of text.
- [ ] Make sure **QPL numbers** look consistent.
- [ ] Check that **dates** are really dates, not plain text.
- [ ] Check for duplicate rows.
- [ ] Write down every change you make.
- [ ] Spot-check at least ten rows against the PDF or the official site.

---

## 🏠 Community workshop kit

Want to share this collection with your neighbors? Here is a ready-to-use plan for a friendly, 90-minute workshop. 🤲

### 🎯 Goals

- 🧭 Help people understand what a Qualified Products List is.
- 🛠️ Give everyone a hands-on experience with real documents.
- 🌱 Show how these skills connect to education, jobs, and local business.

### 🧰 What you need

- 💻 A laptop or computer for each pair of participants (or printed handouts).
- 📁 A copy of the `downloads/` folder on a USB drive, or the repository link for participants to download.
- 🖨️ Printouts of the worked-examples table and the glossary.
- 🍎 Snacks and a friendly attitude. 😊

### 🗓️ The agenda

| Time         | Activity                                 | Notes                                                               |
| ------------ | ---------------------------------------- | ------------------------------------------------------------------- |
| 0:00 to 0:10 | 👋 **Welcome and introductions**         | Everyone shares one reason they came                                |
| 0:10 to 0:25 | 🧭 **What is a QPL?**                    | Use the analogy of a trusted list of tested products                |
| 0:25 to 0:45 | 🔤 **Decode the names**                  | Pairs decode specification names from the worked examples           |
| 0:45 to 1:05 | 📊 **Spreadsheet exploration**           | Sort, filter, and chart a few rows                                  |
| 1:05 to 1:20 | 🏭 **Follow a product to its suppliers** | Open a supplier report and discuss what it shows                    |
| 1:20 to 1:30 | 🌟 **Share and next steps**              | Each person shares one thing they learned and one idea for using it |

### 🧑‍🏫 Facilitator tips

- 🐢 **Go slowly.** Technical names look scary at first. Celebrate small wins.
- 🧑‍🤝‍🧑 **Use pairs.** People learn more when they explain things to each other.
- ❓ **Welcome questions.** If you do not know an answer, say so and look it up together. That is great role modeling.
- 🔗 **Point to the official source.** Remind everyone that https://qpldocs.dla.mil/ is the place to confirm important details.
- 🎁 **Send people home with something.** A one-page glossary or a link to this repository helps the learning continue.

### 💌 A feedback form you can copy

1. What was the most useful thing you learned today?
2. What was confusing?
3. What would you like to try next?
4. Would you come to another session? What topic would you want?

---

### 🖨️ Printable handouts (copy and paste)

Copy these into a document and print them for your group. 📄

#### 📄 Handout 1: How to read a specification name

```text
Example: MIL-PRF-25161D

Step 1. Find the prefix.      MIL-PRF  (a military performance specification)
Step 2. Find the number.      25161
Step 3. Find the letter.      D  (the revision: A is first, then B, C, D...)
Step 4. Look for extras.      (2)    usually an amendment number
                              NOT 3  appears to refer to a notice

Now try these on your own:
  a) MIL-DTL-83406E
  b) MIL-R-8236F NOT 1
  c) MIL-V-27296C NOT 3

Answers are in the mini quiz and the worked examples. Good luck! 🍀
```

#### 📄 Handout 2: Follow a product to its suppliers

```text
[ ] 1. Pick a product title from the Published QPL report.
[ ] 2. Write down the QPL number: ______________________
[ ] 3. Write down the governing specification: ______________________
[ ] 4. Search the downloads folder for the QPL number.
[ ] 5. Open the Suppliers by QPL Number report.
[ ] 6. How many suppliers are listed? ______
[ ] 7. Write one sentence: "This product is ______ and it is supplied by ______."
[ ] 8. Write the date of your file: ______________________
[ ] 9. Confirm one detail at https://qpldocs.dla.mil/  [ ] done
```

#### 📄 Handout 3: Snapshot note template

```text
Snapshot note

Source:           https://qpldocs.dla.mil/
Report name:      ______________________
File name:        ______________________
Date in file name: ______________________
Date I used it:   ______________________
What I did:       ______________________
What I found:     ______________________
What I could not tell from the data: ______________________
Verified at the official site?   [ ] yes   [ ] no
```

---

## 🏆 Hackathon and challenge kit

Run a friendly competition where teams build something useful, creative, or educational from the collection. 🚀

### 📋 Basic format

- ⏱️ **Length:** 3 to 6 hours (or a whole weekend).
- 👥 **Teams:** 2 to 5 people.
- 🧰 **Materials:** This repository, laptops, and any tools teams like to use.
- 🏁 **Output:** A short demo (3 minutes) and a one-page description.

### 🎯 Challenge tracks

| Track           | The challenge                                                                                         |
| --------------- | ----------------------------------------------------------------------------------------------------- |
| 🎓 **Learning** | Create a lesson, a game, or a quiz that teaches what a QPL is                                         |
| 📊 **Insight**  | Find and present something interesting in the data                                                    |
| 🔎 **Search**   | Build a search tool that helps people find the right record fast                                      |
| 🤖 **AI**       | Build an assistant, extractor, or classifier and measure how well it works                            |
| ♿ **Access**   | Make the information easier to understand for more people (plain language, large print, translations) |
| 🎨 **Creative** | Design a poster, infographic, or short video that explains the collection                             |

### 🧮 Judging criteria

| Criterion         | Points | What judges look for                                       |
| ----------------- | ------ | ---------------------------------------------------------- |
| 💡 **Usefulness** | 25     | Would real people benefit from this?                       |
| ✅ **Accuracy**   | 25     | Are the facts and numbers correct? Are limitations stated? |
| 🎨 **Clarity**    | 20     | Is it easy to understand and use?                          |
| 🧪 **Creativity** | 15     | Is the idea fresh and thoughtful?                          |
| 🤝 **Sharing**    | 15     | Can others reuse, learn from, or build on it?              |

### 🏅 Fun awards to give out

- 🥇 **Best overall**
- 🧠 **Best use of AI**
- 🧑‍🏫 **Best for teaching**
- ♿ **Most inclusive**
- 🔍 **Best discovery in the data**
- 🎨 **Most creative presentation**
- 🌱 **Best for beginners**

### 🌍 After the event

Encourage teams to share their projects (with credit to the official source) so that everyone benefits from the effort. 💚

---

## 🧗 Project ideas by level

Not sure where to begin? Choose a level that feels comfortable, and move up when you are ready. 🌱➡️🌳

### 🌱 Beginner projects (no programming needed)

1. 🎨 **Make a one-page poster** that explains what a QPL is, using three real product titles as examples.
2. 🔤 **Create a decoder card.** Make a small printable card that shows how to read a specification name like `MIL-PRF-25161D`.
3. 🧩 **Build a matching game.** Write product titles on one set of cards and plausible uses on another, then play a matching game with friends or classmates.
4. 📊 **Chart the years.** Count how many records were published in each year and make a simple bar chart.
5. 📝 **Write five plain-language summaries.** Choose five product titles and rewrite each as a friendly sentence.
6. 🗂️ **Sort into families.** Group fifty product titles into categories you invent, and explain your reasoning.
7. 🔎 **Keyword hunt.** Choose a word (such as `Valve` or `Aircraft`) and list every record whose title contains it.
8. 🧑‍🏫 **Teach-back video.** Record a two-minute explanation of how to follow a product from the Published QPL report to its supplier report.
9. 📅 **Date detective.** Find the oldest and newest publication dates in the report and describe what you notice.
10. 🧠 **Glossary builder.** Add five new terms to the glossary with your own simple definitions.

### 🌳 Intermediate projects (spreadsheets and light scripting)

1. 📈 **Year-by-year dashboard** with filters for title keywords.
2. 🧮 **Specification-style analysis.** Classify every governing spec as older style, `PRF`, `DTL`, or other, and chart the mix.
3. 🏭 **Supplier counts.** For a set of QPL numbers, count the suppliers in each report and rank the results.
4. 🔤 **Title word frequency.** Count the most common words in the titles and build a word chart.
5. 🗄️ **Relational model.** Build a small database that links QPLs to suppliers and answer five questions with queries.
6. 🔄 **Snapshot comparison.** Compare two dated spreadsheets and list additions, removals, and changes.
7. 🧹 **Cleaning pipeline.** Write down a repeatable cleaning process and apply it to every spreadsheet in the folder.
8. 🧭 **Navigation index.** Create an index spreadsheet that lists every QPL number with a link to its files.
9. 🗣️ **Plain-language glossary of titles.** Create a lookup table of common title phrases and their simple meanings.
10. 📚 **Study guide.** Turn the worked examples into a printable study guide with questions and an answer key.

### 🌲 Advanced projects (programming, data science, and AI)

1. 💬 **Retrieval-based question-answering assistant** with citations that link back to the source record.
2. 🏷️ **Entity extraction pipeline** that pulls QPL numbers, specification names, and dates from the PDFs and checks them against the spreadsheets.
3. 📑 **PDF table reconstruction benchmark** that compares several tools and publishes the results.
4. 🔎 **Semantic search engine** for titles and specification names, with a tested set of example searches.
5. 🕸️ **Supplier–QPL network graph** that shows which suppliers appear under which QPL numbers.
6. 📈 **Automated change report** that runs when a new snapshot is added and writes a plain-language summary.
7. 🧪 **Evaluation set** of verified questions and answers for testing language models on structured records.
8. 🗂️ **Automatic categorizer** trained on hand-labelled titles, with an error analysis.
9. 🧬 **Version-history tracker** that follows how a specification's revision letter and amendments change across snapshots.
10. 🌍 **Multilingual explainer** that gives plain-language explanations of titles in several languages, with human review for accuracy.

---

## 📖 Case studies

These short stories are **fictional scenarios** created to help you practice. They use the kinds of tasks real people might face. 🎭 Use them for discussion, writing, or role-play.

### 🏭 Case study 1: The small workshop

**The situation.** Amara runs a small workshop that makes metal fittings. A customer asks whether the workshop could someday supply items for aircraft equipment. Amara knows very little about specifications and does not know where to begin.

**What Amara does.**

1. 📖 Reads the glossary to understand the vocabulary.
2. 🔎 Searches the Published QPL spreadsheet for titles that include words related to her products.
3. 📝 Notes the QPL numbers and governing specifications for three promising records.
4. 🏭 Opens the matching Suppliers by QPL Number reports to see which companies are already listed.
5. 🌐 Visits https://qpldocs.dla.mil/ to confirm the details and learn more about the next steps.

**Discussion questions.**

- What did Amara learn from the Published QPL report that she could not have learned by guessing?
- Why is it important for her to confirm the information on the official site?
- What other sources might she consult (a mentor, a trade association, a local business support center)?

**Writing task.** Write a one-page plan describing what Amara should do over the next month.

### 🎓 Case study 2: The data science class

**The situation.** A university class has ten days to complete a mini-project with a real dataset. Their instructor provides the Published QPL spreadsheet.

**What the class does.**

1. 🧹 Cleans the data using the cleaning checklist.
2. ❓ Chooses a question: _"Has the way specifications are named changed over time?"_
3. 🔢 Classifies governing specs as older style, `PRF`, `DTL`, or other.
4. 📊 Compares those groups with publication years.
5. 🧠 Writes a summary that includes a clear discussion of what the data **cannot** show.

**Discussion questions.**

- Does the publication date of a record tell you when the specification was first written? Why or why not?
- What additional information would the class need to answer their question properly?
- How could they make their analysis reproducible so that another class could repeat it?

**Writing task.** Write a 500-word reflection on the limitations of using a published list to study history.

### 🧑‍💼 Case study 3: The new procurement assistant

**The situation.** Jordan has just joined a purchasing team. A senior colleague mentions "QPL-83054" in a meeting, and Jordan wants to understand what it means.

**What Jordan does.**

1. 🔍 Searches the files for `QPL-83054`.
2. 📋 Finds the record: a governing specification and a title about baffle and inerting material for aircraft fuel tanks.
3. 🏭 Opens the supplier report to see which companies are listed.
4. 🗓️ Notes the date of the snapshot in a personal notebook.
5. 🧑‍🤝‍🧑 Asks the senior colleague what part of the process Jordan's team handles.

**Discussion questions.**

- Why was it helpful for Jordan to look up the record _before_ asking questions?
- Why does Jordan write down the snapshot date?
- What questions should Jordan ask the colleague next?

**Role-play.** Two people act out the conversation: one is Jordan, and the other is the senior colleague. Practice asking good questions politely.

### 🤖 Case study 4: The question-answering assistant

**The situation.** A student team builds a chatbot that answers questions about the collection. In testing, the chatbot gives a confident answer about a supplier that does not appear anywhere in the files.

**What the team does.**

1. 🛑 Recognizes the problem: the chatbot is guessing instead of using the data.
2. 🔗 Changes the design so that every answer must include a link to the source record.
3. 🚫 Adds a rule: if no matching record is found, the assistant says _"I could not find that in the collection."_
4. 🧪 Creates a test set of 50 questions, including ten that **should not** have answers.
5. 📏 Measures how often the chatbot answers correctly, cites correctly, and declines correctly.

**Discussion questions.**

- Why is "I don't know" sometimes the most helpful answer?
- How can the team make sure the test set is fair?
- What should the chatbot tell users about the date of the data?

**Project task.** Write a one-page "model card" for the chatbot that explains what it can do, what it cannot do, and how it was tested.

### 🧑‍🏫 Case study 5: The library workshop

**The situation.** A librarian wants to run a workshop for job seekers and local small-business owners, but has no technical background.

**What the librarian does.**

1. 📚 Uses the community workshop kit in this README.
2. 🧑‍🤝‍🧑 Pairs participants so that more experienced people can help beginners.
3. 🖨️ Prints the worked examples and glossary as handouts.
4. 🎁 Ends the session by sharing the repository link and inviting people to return.

**Discussion questions.**

- Why is the pair format helpful for mixed-experience groups?
- What might make a first-time participant feel welcome?
- How could the librarian measure whether the workshop was useful?

---

## 🧠 Discussion questions and mini quiz

### 💬 Twenty discussion questions

1. Why do you think lists of qualified products exist?
2. What are the benefits of testing a product once and publishing the result?
3. What are the possible drawbacks of relying on a list?
4. Why might a buyer prefer a list of qualified suppliers to starting from scratch?
5. What is the difference between a specification and a product?
6. Why do specifications have revision letters?
7. Why might amendments or notices be needed after a specification is published?
8. Why is it important to record the date of a snapshot?
9. What might a spreadsheet show that a PDF does not, and vice versa?
10. How could a list of suppliers help a buyer manage risk?
11. Why is it risky to depend on one supplier for everything?
12. What would you want to know about a supplier that the report does not tell you?
13. How do published lists support transparency?
14. What are the limits of transparency?
15. What does "verify at the official source" mean, and why does it matter?
16. How might two researchers reach different conclusions from the same data?
17. How can you tell the difference between what the data shows and what you assume?
18. What ethical responsibilities do you have when you share information you did not create?
19. How could this collection help people in your community?
20. If you could add one feature to this collection, what would it be?

### 📝 A mini quiz on the nine worked examples

Use the nine rows in the worked-examples table (collected 30 November 2026) to answer these questions. The answer key follows. ✅

1. How many of the nine records were published in 2026?
2. How many were published in 2025?
3. Which record has the most recent publication date?
4. Which record has the earliest publication date?
5. How many titles contain the word `Aircraft`?
6. How many titles contain the word `Oxygen`?
7. How many governing specifications use the `MIL-PRF-` style?
8. How many use the `MIL-DTL-` style?
9. How many use an older single-letter style such as `MIL-C-`, `MIL-R-`, or `MIL-V-`?
10. What is the revision letter in `MIL-DTL-83406E`?

<details>
<summary>👀 Click to see the answer key</summary>

1. **7** records were published in 2026 (QPL-6529, QPL-6645, QPL-27260, QPL-27296, QPL-38271, QPL-83054, and QPL-83406).
2. **2** records were published in 2025 (QPL-8236 and QPL-25161).
3. **QPL-83406**, published 11/19/2026.
4. **QPL-25161**, published 05/07/2025.
5. **3** titles contain `Aircraft` (QPL-6529, QPL-27260, and QPL-83054).
6. **2** titles contain `Oxygen` (QPL-27296 and QPL-38271).
7. **2** use `MIL-PRF-` (QPL-25161 and QPL-27260).
8. **4** use `MIL-DTL-` (QPL-6645, QPL-38271, QPL-83054, and QPL-83406).
9. **3** use an older single-letter style (QPL-6529, QPL-8236, and QPL-27296).
10. The revision letter is **E**.

</details>

---

## 📅 Self-study plans

Prefer to learn at your own pace? Pick a plan below. 🧑‍🎓

### 🗓️ A 5-day starter plan (about 30 to 45 minutes per day)

| Day | Focus                      | Activity                                                                              |
| --- | -------------------------- | ------------------------------------------------------------------------------------- |
| 1️⃣  | **Understand the idea**    | Read "What is this?" and the glossary. Write down three questions.                    |
| 2️⃣  | **Read the data**          | Study the column table and the worked examples. Complete the guided reading exercise. |
| 3️⃣  | **Use a spreadsheet**      | Follow Tutorial 1 to sort, filter, and chart the Published QPL spreadsheet.           |
| 4️⃣  | **Follow a product**       | Follow Tutorial 2 to move from a product title to its supplier report.                |
| 5️⃣  | **Share what you learned** | Write a one-page summary or teach a friend. Take the mini quiz.                       |

### 🗓️ A 4-week deeper plan

| Week       | Goal        | Activities                                                                                        |
| ---------- | ----------- | ------------------------------------------------------------------------------------------------- |
| **Week 1** | Foundations | Complete the 5-day plan. Add three new terms to the glossary.                                     |
| **Week 2** | Analysis    | Finish the cleaning checklist and a year-by-year chart. Write a short analysis with limitations.  |
| **Week 3** | Connections | Choose five QPL numbers and compare their supplier reports. Build a small table of your findings. |
| **Week 4** | Create      | Pick one project from the beginner or intermediate list and complete it. Share it with someone.   |

### 🧰 One-page cheat sheet

| I want to...                | I should...                                                                    |
| --------------------------- | ------------------------------------------------------------------------------ |
| Understand a term           | Check the glossary                                                             |
| Read a specification name   | Break it into prefix, number, revision letter, and extras                      |
| Find a product              | Search the Published QPL spreadsheet for keywords in the title                 |
| Find suppliers              | Search the `downloads/` folder for the QPL number and open the supplier report |
| Check how fresh a file is   | Look at the date at the end of the file name                                   |
| Analyze data                | Use the Excel file and the cleaning checklist                                  |
| Read or share               | Use the PDF                                                                    |
| Confirm something important | Visit https://qpldocs.dla.mil/                                                 |
| Report a problem            | Open an Issue on GitHub                                                        |
| Help others                 | Share what you made and credit the source                                      |

---

## 🚀 Getting started

It takes less than a minute. ⏱️

### 🖱️ Option 1: Download a ZIP (easiest)

1. 🌐 Go to the repository page on GitHub: https://github.com/PrajwalKoirala638/qpldocs-dla-mil-documentation
2. 🟢 Click the green **Code** button.
3. 📦 Choose **Download ZIP**.
4. 📂 Unzip the file on your computer.
5. 📁 Open the **`downloads/`** folder.
6. 🎉 Start exploring!

### 💻 Option 2: Clone with Git

```bash
git clone https://github.com/PrajwalKoirala638/qpldocs-dla-mil-documentation.git
cd qpldocs-dla-mil-documentation
```

Later, to get the newest files, run:

```bash
git pull
```

### 🔍 Option 3: Browse a single file on GitHub

You do not have to download everything. Open the **`downloads/`** folder on GitHub, click a file, and use the download button. This is a good choice if you only need one or two reports. 🎯

### 🧭 First five minutes: a suggested path

1. 📖 Skim the glossary in this README.
2. 📄 Open the Published QPL **PDF** to see the overall layout.
3. 📊 Open the Published QPL **spreadsheet** and try sorting and filtering.
4. 🏭 Pick one QPL number and open its supplier report.
5. ✍️ Write down one question you would like to answer with this collection. That question is your first project! 🌟

---

## 🔄 Keeping the docs fresh

The official list can change over time. To keep this collection current, the repository includes a small Python helper (`main.py`) that collects the reports from the official website and saves them in the `downloads/` folder with the current date in each file name.

You do not need to use it to benefit from the collection. If you do want to run it yourself:

```bash
pip install playwright openpyxl
playwright install chromium
python main.py
```

A few friendly notes:

- 🙏 **Be kind to the official website.** Run the helper occasionally, not constantly.
- 🗓️ **Dates matter.** Running it on a new day creates a new dated copy, and running it again on the same day replaces that day's files.
- 💾 **To keep the repository small and quick to download,** this collection keeps the **Excel** and **PDF** versions of each report.
- 🧑‍💻 **Curious how it works?** The code is short and commented, but you never have to read it to use the documents.

---

## ❓ Frequently asked questions

### 🧭 About the collection

**1. What exactly is this repository?**
A shared collection of reports from the official DLA QPL website, organized in one place with predictable file names so that people can learn from them, teach with them, and build with them.

**2. Is it official?**
No. It is an independent, unofficial project that copies publicly available reports for convenience. The official source is https://qpldocs.dla.mil/.

**3. Who is it for?**
Anyone: students, teachers, researchers, trainers, small-business owners, developers, librarians, and curious people.

**4. Is it free?**
Yes. The project uses the MIT License, and there are no accounts or fees.

**5. How many records are there?**
When this collection was last gathered (30 November 2026), the Published QPL report showed 697 records. The number can change, so check the file date and the official site.

**6. Why are there so many files?**
Because there is one Published QPL report plus one Suppliers by QPL Number report for each QPL number, each in two formats. The predictable file names make them easy to search.

**7. Why only Excel and PDF?**
Those two formats cover nearly every use: spreadsheets for analysis and PDFs for reading and sharing. Keeping just two formats also keeps the repository smaller and faster to download.

### 📅 About dates and freshness

**8. How do I know how recent a file is?**
Look at the date at the end of the file name, for example `2026-11-30`.

**9. Can I trust that the data is current?**
Treat every file as a **snapshot**. For anything important, confirm at the official website.

**10. What if I find an error or a missing report?**
Please open an **Issue** on GitHub with the file name and a short description. 💚

**11. Will you keep adding new dates?**
The project is designed so that new dated copies can be added over time. See the roadmap for ideas.

### 🧑‍🏫 About learning and teaching

**12. I know nothing about specifications. Can I still use this?**
Absolutely. The glossary and worked examples were written for beginners. Start with the guided reading exercise.

**13. Can I use this in my classroom?**
Yes. Please feel free to adapt the lesson ideas. A short note about where the data comes from and when it was collected is always a good habit.

**14. Do I need special software?**
No. Any PDF reader opens the PDFs, and any spreadsheet program (Excel, LibreOffice Calc, Google Sheets) opens the Excel files.

**15. What age group is this suitable for?**
The data itself is technical, but the activities can be adapted from upper-primary or middle school (patterns, sorting, charts) through university research projects.

### 🤖 About AI and data work

**16. Can I use the files to train or test AI tools?**
You are welcome to use them for learning, experiments, and demonstrations. Please follow any rules that apply in your region, your organization, and the services you use, and always credit the official source.

**17. Is the spreadsheet "clean" data?**
It is consistent and structured, but real reports often contain title rows, repeated headers, or extra spaces. Use the cleaning checklist in the tutorials.

**18. Can I trust an AI assistant built on this data?**
Only as much as you verify it. Build in links to the source records, show dates, and allow the assistant to say "I don't know."

**19. Why is it useful to have the same report as both a spreadsheet and a PDF?**
Because one version is easy for programs to read and the other shows how a real document looks. Comparing them is a great way to test document-reading tools.

### 🤝 About sharing and credit

**20. Can I share these files with others?**
Yes. Sharing is encouraged. Please keep a note of the source and the date.

**21. How should I credit this collection?**
See the "How to cite this collection" section below.

**22. Can I contribute?**
Yes. See the contributing section. Every kind of help is welcome, from fixing a typo to building a new lesson.

**23. Is this advice I can rely on for buying or compliance decisions?**
No. These files are for learning and information. For real decisions, consult the official source and qualified professionals.

**24. Can businesses use this?**
Yes. Businesses can use the collection for research and training, always confirming important details at the official website.

**25. Where can I get help?**
Open an **Issue** on GitHub, or check the troubleshooting section below.

---

## 🩺 Troubleshooting

| Problem                                                    | What to try                                                                                              |
| ---------------------------------------------------------- | -------------------------------------------------------------------------------------------------------- |
| 😕 **The spreadsheet shows odd characters**                | Open it with a modern spreadsheet program and make sure it is opened as an Excel file, not as plain text |
| 🔢 **Numbers look like dates, or dates look like numbers** | Change the column format: set dates to a date format and QPL numbers to text                             |
| 📏 **The columns look too narrow**                         | Select all columns and use "Auto-fit column width"                                                       |
| 🧱 **My tool reads the wrong row as the header**           | Tell your tool which row has the column names, or delete the rows above the header in a copy of the file |
| 🔍 **I cannot find a QPL number**                          | Search by the number only (for example `6529`) in case your search tool is picky about the dash          |
| 📄 **The PDF will not open**                               | Try another PDF reader or your web browser                                                               |
| 📥 **The download is slow**                                | Download only the files you need instead of the entire repository                                        |
| 🗓️ **I do not know which file is newest**                  | Sort by name, then look at the dates at the end of the file names                                        |
| ❓ **I found something that looks wrong**                  | Compare it with the official site, then open an Issue with the file name and a description               |

---

## 🌱 Using these docs responsibly

Information is most valuable when we use it thoughtfully. 💙

- ✅ **Verify.** Treat these files as a convenient starting point. For anything important, confirm at https://qpldocs.dla.mil/.
- 🗓️ **Mention the date.** Whenever you share a number or a finding, say which snapshot it comes from.
- 🙏 **Be kind to the source.** Avoid sending constant, repeated requests to the official website.
- 🧠 **Be honest about limits.** If your analysis has gaps, say so.
- 🔐 **Follow the rules that apply to you.** Laws, school policies, workplace policies, and the terms of any tools or services you use matter.
- 🤖 **Label AI output.** If a tool generated an answer, say so, and include a link back to the source record.
- 🚫 **Do not present this as official.** This is an independent, unofficial collection.
- 🤝 **Share kindly.** Credit others, and help beginners feel welcome.

---

## ♿ Accessibility and inclusion

Everyone deserves to be able to use this collection. 🌈

### 🧑‍🦯 For readers who use screen readers or other assistive tools

- 📊 The **spreadsheet files** are often easier for assistive tools to navigate than PDFs, because the data is in clearly labelled rows and columns.
- 🗣️ If a PDF is hard to read with your tools, try the matching spreadsheet.

### 🔤 For readers who prefer plain language

- 📖 Use the glossary and the worked examples to understand the vocabulary.
- 🧑‍🏫 Ask a teacher, tutor, or friend to read a few rows with you. Learning together is wonderful.

### 🌍 For multilingual communities

- 🌐 Consider building bilingual glossaries and translated study guides, then sharing them back so that others can use them too.
- 🔢 Numbers and specification names stay the same across languages, which makes it easier to compare notes with someone who speaks a different language.

### 🧑‍🎨 Ideas for more inclusive materials

- 🔎 **Large-print handouts** of the worked examples.
- 🎧 **Audio explanations** of how to read a specification name.
- 🖼️ **Visual guides** that show the path from a specification to a QPL to suppliers.
- 🧩 **Simple "starter" versions** with only ten rows for first-time learners.

If something in this collection is hard to use, please tell us. Your feedback helps make it better for everyone. 💬

---

## 📎 How to cite this collection

Good citations help others find the source and see how fresh the information is. ✍️

**Suggested format:**

> Defense Logistics Agency. _Qualified Products List reports._ Collected from https://qpldocs.dla.mil/ and shared in the repository "qpldocs-dla-mil-documentation" by PrajwalKoirala638. Snapshot dated YYYY-MM-DD. https://github.com/PrajwalKoirala638/qpldocs-dla-mil-documentation

**Tips:**

- 🗓️ Replace `YYYY-MM-DD` with the date in the file name you used.
- 🆔 Mention the specific report and QPL number when it matters.
- 🏛️ For important statements, cite the official website directly as well.

---

## 🤝 Contributing

Everyone is welcome here, whatever your experience level. 🎉

### 🌟 Ways to help

- 🐛 **Report a problem.** Open an Issue about a missing report, a broken file, or something confusing.
- 💡 **Suggest an idea.** Tell us about a lesson, a tool, or a use case you would love to see.
- 📝 **Improve the README.** Fix typos, add clearer explanations, or write new examples.
- 🧑‍🏫 **Share a lesson plan.** If you used the collection in a class or workshop, share what worked.
- 🤖 **Share a tool or notebook.** Built a search tool, dashboard, or analysis? Tell us about it.
- 🌍 **Translate.** Help make the glossary and guides available in more languages.
- ♿ **Improve accessibility.** Suggest or create more accessible versions of the materials.

### 🪜 How to contribute (step by step)

1. 🍴 **Fork** the repository on GitHub.
2. 🌿 Create a **branch** for your change.
3. ✏️ Make your improvement.
4. 💾 **Commit** with a short, clear message.
5. 📬 Open a **Pull Request** and describe what you changed and why.

### 💬 Community spirit

- 🤗 Be kind, patient, and encouraging, especially to beginners.
- 🙌 Assume good intentions.
- 🔎 Give specific, helpful feedback.
- 🎉 Celebrate each other's progress.

---

## 🔮 Roadmap and ideas for the future

Here are some of the ideas that could make this collection even better. Suggestions are always welcome! 🌱

- 🗓️ **More dated snapshots** so that change over time becomes easier to study.
- 🧾 **A data dictionary file** that documents every column in detail.
- 🧹 **Cleaned CSV versions** of the Published QPL data for quick use in programs.
- 📚 **A lesson-plan folder** with printable handouts and slides.
- 🔤 **A bigger glossary** with more terms and translations.
- 🧠 **Sample notebooks** that show simple analyses step by step.
- 🔄 **A change log** that summarizes what is different between snapshots.
- 🌍 **Translated guides** in more languages.
- 🧪 **A small evaluation set** with questions and answers for testing tools.
- 🏘️ **Community stories** from classrooms and workshops that used the collection.

---

## 📜 License and disclaimer

- 📜 This project is released under the **MIT License**. See the [LICENSE](LICENSE) file for the full text.
- 🏛️ This is an **independent, unofficial project**. It is **not affiliated with, endorsed by, or maintained by** the Defense Logistics Agency or the U.S. Department of Defense.
- ✅ The documents come from the publicly available QPL website. They may be out of date by the time you read them, so **always verify important information at the official source: https://qpldocs.dla.mil/**
- 🛡️ Nothing here is legal, procurement, safety, or compliance advice.
- 🙏 The official website and its contents belong to their respective owners. This repository only aims to make public information easier to learn from.

---

## 💙 Thank you

Thank you for being here. Whether you read one page or build something amazing, you are part of a community that believes **information is better when it is shared.** 🌍

- 📚 Learn something new.
- 🧑‍🏫 Teach someone else.
- 🛠️ Build something useful.
- 🤝 Share it with your community.

<p align="center">
  Made with 💙 to help people learn, teach, build, and grow together.<br>
  ⭐ If these docs help you, please give the repository a star and share it with someone who might benefit!
</p>

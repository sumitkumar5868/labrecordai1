# 🧪 LabRecordAI

**AI Lab Record Generator** — Built from Stitch UI design  
100% Free · Fully Local · No API Key Required

---

## 📁 Project Structure

```
labrecordai/
├── app.py                 ← Flask backend (AI engine + doc builder)
├── requirements.txt
├── README.md
├── templates/
│   └── index.html         ← Full Stitch UI (Tailwind dark theme)
└── static/
    ├── scripts.js         ← All JS: tabs, preview, generate, download
    └── images/            ← (runtime images go here)
```

---

## 🚀 Setup (3 steps)

### 1. Install Graphviz (system binary)

| OS | Command |
|---|---|
| **Windows** | Download from https://graphviz.org/download/ → check "Add to PATH" |
| **macOS** | `brew install graphviz` |
| **Ubuntu** | `sudo apt-get install graphviz` |

### 2. Install Python packages

```bash
pip install flask python-docx graphviz
```

### 3. Run

```bash
cd labrecordai
python app.py
```

Open → **http://localhost:5000**

---

## 🎯 How to Use

1. **Fill Header Details** — school, subject, semester, date, experiment
2. **Type a Topic** — e.g. `binary search`, `linked list`, `stack`, `bubble sort`
3. **Select Sections** — tick what you want in the document
4. **Click Preview** (eye icon) — see content instantly in the right panel
5. **Click Generate** — download the complete `.docx` file automatically

---

## ⌨️ Shortcuts

| Key | Action |
|---|---|
| `Ctrl + Enter` | Generate & Download |
| `Ctrl + P` | Preview Content |

---

## 🧠 Supported Topics

The AI engine has optimized templates for:

| Topic | Keywords |
|---|---|
| Sorting | bubble sort, insertion sort, merge sort, quick sort, heap sort |
| Searching | binary search, linear search |
| Linked List | singly, doubly, circular linked list |
| Stack | push, pop, LIFO, undo, expression |
| Queue | enqueue, dequeue, FIFO, circular, priority |
| Tree / BST | binary tree, BST, AVL, traversal, in-order |
| Graph | BFS, DFS, Dijkstra, adjacency list |
| Hash Table | hash, dictionary, chaining, probing |
| *Any other* | Smart default template |

---

## 📄 Document Sections

| Section | Contents |
|---|---|
| Algorithm | AIM, step-by-step algorithm, complexity analysis |
| Flowchart | Graphviz-generated PNG, embedded in .docx |
| System Diagram | Data flow / architecture diagram |
| Python Code | Fully documented source code |
| Compilation Errors | 3 common errors with causes and fixes |
| Program Output | Expected terminal output |
| Viva Questions | 5 exam-ready Q&A pairs |

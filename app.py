"""
LabRecordAI — Flask Backend
100% Free · No API Key · Runs Locally
"""

import io, os, re, uuid, json, textwrap, tempfile, datetime
from flask import Flask, render_template, request, send_file, jsonify
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import graphviz

app = Flask(__name__)

# ═══════════════════════════════════════════════════════════════
#  AI CONTENT ENGINE  (template-based, 100% free, no API key)
# ═══════════════════════════════════════════════════════════════

CONTENT_DB = {
    # ── SORTING ────────────────────────────────────────────────
    "sorting": {
        "keywords": ["sort","bubble","insertion","selection","merge","quick","heap","radix","counting"],
        "aim": "To implement and study {topic} in Python and analyze its time and space complexity.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Read the unsorted list of n elements as input."),
            ("Step 3", "Initialize loop variables and comparison counters."),
            ("Step 4", "Iterate through the list using an outer loop from i = 0 to n-1."),
            ("Step 5", "For each position i, use an inner loop to compare adjacent elements."),
            ("Step 6", "If the current element is greater than the next, swap them."),
            ("Step 7", "Continue iterating until no swaps are needed (list is sorted)."),
            ("Step 8", "Display the sorted list as output."),
            ("Step 9", "Stop."),
        ],
        "complexity": "Time Complexity: O(n²) average · O(n log n) for efficient variants\nSpace Complexity: O(1) auxiliary (in-place)",
        "code": '''\
def bubble_sort(arr):
    """
    Bubble Sort — {topic}
    Repeatedly compares adjacent elements and swaps if out of order.
    Time: O(n²)  |  Space: O(1)
    """
    n = len(arr)
    for i in range(n):
        swapped = False
        for j in range(0, n - i - 1):
            if arr[j] > arr[j + 1]:
                arr[j], arr[j + 1] = arr[j + 1], arr[j]
                swapped = True
        if not swapped:          # Early exit if already sorted
            break
    return arr

# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    data = [64, 34, 25, 12, 22, 11, 90]
    print("Original List :", data)
    result = bubble_sort(data.copy())
    print("Sorted   List :", result)
''',
        "errors": [
            ("IndexError",   "arr[j+1] accessed when j == n-1",          "Use range(0, n-i-1) to prevent out-of-bounds."),
            ("TypeError",    "Comparing int with str (mixed list)",        "Ensure all elements share the same comparable type."),
            ("RecursionError","Unbounded recursion in recursive variants", "Always define a proper base case."),
        ],
        "output": "Original List : [64, 34, 25, 12, 22, 11, 90]\nSorted   List : [11, 12, 22, 25, 34, 64, 90]",
        "viva": [
            ("What is the best-case time complexity of Bubble Sort?",
             "O(n) when the list is already sorted (with the early-exit optimization)."),
            ("What is the difference between stable and unstable sort?",
             "A stable sort preserves the relative order of equal elements; an unstable sort may not."),
            ("Why is Merge Sort preferred for linked lists?",
             "Merge Sort doesn't require random access and runs in O(n log n) regardless of input."),
            ("What is an in-place sorting algorithm?",
             "One that sorts using only O(1) extra memory beyond the input array."),
            ("Explain the divide-and-conquer strategy used in sorting.",
             "The array is split into halves, each half is sorted recursively, and then merged."),
        ],
    },

    # ── SEARCHING ──────────────────────────────────────────────
    "searching": {
        "keywords": ["search","binary","linear","find","lookup","sequential"],
        "aim": "To implement {topic} in Python and compare its efficiency with linear search.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Read the sorted array A and target element x as input."),
            ("Step 3", "Set low = 0 and high = len(A) - 1."),
            ("Step 4", "While low ≤ high:"),
            ("Step 4a", "  Compute mid = (low + high) // 2."),
            ("Step 4b", "  If A[mid] == x → Return mid (Element Found)."),
            ("Step 4c", "  If A[mid] < x  → Set low = mid + 1 (search right half)."),
            ("Step 4d", "  Else            → Set high = mid - 1 (search left half)."),
            ("Step 5", "If x is not found, return -1 (Not Found)."),
            ("Step 6", "Stop."),
        ],
        "complexity": "Time Complexity: O(log n)\nSpace Complexity: O(1) iterative · O(log n) recursive",
        "code": '''\
def binary_search(arr, target):
    """
    Binary Search — {topic}
    Repeatedly halves the search space on a sorted array.
    Time: O(log n)  |  Space: O(1)
    """
    low, high = 0, len(arr) - 1

    while low <= high:
        mid = (low + high) // 2

        if arr[mid] == target:
            return mid                   # Found
        elif arr[mid] < target:
            low = mid + 1                # Search right half
        else:
            high = mid - 1              # Search left half

    return -1                            # Not found

# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    data   = [11, 12, 22, 25, 34, 64, 90]
    target = 25

    idx = binary_search(data, target)
    if idx != -1:
        print(f"Element {{target}} found at index {{idx}}.")
    else:
        print(f"Element {{target}} not found in the array.")
''',
        "errors": [
            ("ValueError",    "Searching an unsorted array with binary search",     "Always sort the array before applying binary search."),
            ("InfiniteLoop",  "low/high not updated inside the while loop",         "Ensure low=mid+1 and high=mid-1 are both present."),
            ("NameError",     "Variable 'target' used before assignment",           "Define all variables before referencing them."),
        ],
        "output": "Element 25 found at index 3.",
        "viva": [
            ("Why must the array be sorted for binary search?",
             "Binary search eliminates half the search space based on sorted order; this logic breaks for unsorted data."),
            ("What is the worst-case scenario for linear search?",
             "O(n) — when the target is at the last position or not present at all."),
            ("How does hashing achieve O(1) average search time?",
             "A hash function maps keys directly to memory indices, bypassing comparisons."),
            ("What is the difference between BFS and DFS searching?",
             "BFS explores nodes level-by-level using a queue; DFS goes depth-first using recursion or a stack."),
            ("When should you prefer linear search over binary search?",
             "For small or unsorted lists where sorting overhead would outweigh the benefit."),
        ],
    },

    # ── LINKED LIST ────────────────────────────────────────────
    "linked_list": {
        "keywords": ["linked","list","node","singly","doubly","circular","pointer"],
        "aim": "To implement a {topic} in Python and perform insert, delete, and traversal operations.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Define a Node class containing data and a next pointer."),
            ("Step 3", "Define a LinkedList class with head initialized to None."),
            ("Step 4", "INSERT at end: Create a new node. If head is None, set head = new node. Else traverse to the last node and set last.next = new node."),
            ("Step 5", "DELETE by value: Traverse the list to find the node. Update the previous node's next pointer to skip the target node."),
            ("Step 6", "DISPLAY: Start at head. Print each node's data until next is None."),
            ("Step 7", "Stop."),
        ],
        "complexity": "Insertion at head: O(1)  |  Insertion at end / Search / Delete: O(n)",
        "code": '''\
class Node:
    """Represents a single node in the linked list."""
    def __init__(self, data):
        self.data = data
        self.next = None


class LinkedList:
    """
    Singly Linked List — {topic}
    Supports: insert_end, insert_front, delete, display
    """
    def __init__(self):
        self.head = None

    # ── Insert at the end ──────────────────────────────────────
    def insert_end(self, data):
        new_node = Node(data)
        if not self.head:
            self.head = new_node
            return
        curr = self.head
        while curr.next:
            curr = curr.next
        curr.next = new_node

    # ── Insert at the front ────────────────────────────────────
    def insert_front(self, data):
        new_node = Node(data)
        new_node.next = self.head
        self.head = new_node

    # ── Delete by value ────────────────────────────────────────
    def delete(self, key):
        curr = self.head
        if curr and curr.data == key:
            self.head = curr.next
            return
        while curr and curr.next:
            if curr.next.data == key:
                curr.next = curr.next.next
                return
            curr = curr.next
        print(f"Value {{key}} not found in list.")

    # ── Display the list ───────────────────────────────────────
    def display(self):
        elements, curr = [], self.head
        while curr:
            elements.append(str(curr.data))
            curr = curr.next
        print(" -> ".join(elements) + " -> NULL")


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    ll = LinkedList()
    for val in [10, 20, 30, 40]:
        ll.insert_end(val)

    print("After insertions:")
    ll.display()

    ll.delete(20)
    print("After deleting 20:")
    ll.display()
''',
        "errors": [
            ("AttributeError", "Accessing .next on None (reached end of list)",      "Always check 'if curr' before accessing curr.next."),
            ("InfiniteLoop",   "Circular reference not broken during deletion",       "Ensure prev.next is correctly re-linked after delete."),
            ("TypeError",      "Comparing incompatible types inside nodes",           "Validate data type consistency before insertion."),
        ],
        "output": "After insertions:\n10 -> 20 -> 30 -> 40 -> NULL\nAfter deleting 20:\n10 -> 30 -> 40 -> NULL",
        "viva": [
            ("What is the main advantage of a linked list over an array?",
             "Dynamic memory allocation — no pre-defined size; O(1) insert/delete at head."),
            ("What is a doubly linked list?",
             "Each node has both next and prev pointers, enabling bidirectional traversal."),
            ("How do you detect a cycle in a linked list?",
             "Use Floyd's algorithm: a slow pointer (1 step) and a fast pointer (2 steps) will meet if a cycle exists."),
            ("What is a circular linked list?",
             "The last node's next pointer points back to the head node instead of None."),
            ("What is the time complexity for inserting at the middle of a linked list?",
             "O(n) to traverse to the position, then O(1) to perform the insertion."),
        ],
    },

    # ── STACK ──────────────────────────────────────────────────
    "stack": {
        "keywords": ["stack","push","pop","lifo","undo","parenthesis","expression","postfix"],
        "aim": "To implement a Stack data structure in Python and demonstrate LIFO operations.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Initialize an empty list to serve as the stack."),
            ("Step 3", "PUSH(x): Append element x to the top of the stack."),
            ("Step 4", "POP(): If the stack is not empty, remove and return the top element. Else raise StackUnderflow."),
            ("Step 5", "PEEK(): Return the top element without removing it."),
            ("Step 6", "isEmpty(): Return True if stack has no elements, False otherwise."),
            ("Step 7", "Display the current state of the stack after each operation."),
            ("Step 8", "Stop."),
        ],
        "complexity": "Push / Pop / Peek: O(1)  |  Search: O(n)  |  Space: O(n)",
        "code": '''\
class Stack:
    """
    Stack — {topic}
    LIFO (Last In, First Out) data structure.
    """
    def __init__(self):
        self._data = []

    # ── Core Operations ────────────────────────────────────────
    def push(self, item):
        self._data.append(item)
        print(f"  Pushed: {{item}}")

    def pop(self):
        if self.is_empty():
            raise IndexError("Stack Underflow — cannot pop from an empty stack.")
        item = self._data.pop()
        print(f"  Popped: {{item}}")
        return item

    def peek(self):
        if self.is_empty():
            raise IndexError("Stack is empty.")
        return self._data[-1]

    # ── Utility ────────────────────────────────────────────────
    def is_empty(self):
        return len(self._data) == 0

    def size(self):
        return len(self._data)

    def display(self):
        print("  Stack (top → bottom):", self._data[::-1])


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    s = Stack()

    print("Pushing elements:")
    for val in [10, 20, 30]:
        s.push(val)

    s.display()
    print(f"\\n  Top element (peek): {s.peek()}")

    print("\\nPopping elements:")
    s.pop()
    s.display()
''',
        "errors": [
            ("IndexError",    "Popping from an empty stack (underflow)",              "Call is_empty() before pop() and raise a clear error."),
            ("OverflowError", "Pushing beyond a fixed-capacity stack",               "Use a dynamic Python list or check size against limit."),
            ("AttributeError","Calling push()/pop() on an uninitialized Stack object","Always instantiate the class: s = Stack() before use."),
        ],
        "output": "Pushing elements:\n  Pushed: 10\n  Pushed: 20\n  Pushed: 30\n  Stack (top → bottom): [30, 20, 10]\n\n  Top element (peek): 30\n\nPopping elements:\n  Popped: 30\n  Stack (top → bottom): [20, 10]",
        "viva": [
            ("What does LIFO mean?",
             "Last In, First Out — the most recently pushed element is the first to be popped."),
            ("Name four real-world applications of stacks.",
             "Browser back button, undo/redo in editors, function call stack, and expression evaluation."),
            ("What is stack overflow?",
             "It occurs when the stack exceeds its maximum capacity, commonly due to deep or infinite recursion."),
            ("How is a stack used in DFS graph traversal?",
             "DFS uses a stack to track nodes to visit; nodes are pushed when discovered and popped when fully explored."),
            ("What is the difference between a stack and a queue?",
             "Stack is LIFO — inserts and removes from the same end. Queue is FIFO — inserts at rear, removes from front."),
        ],
    },

    # ── QUEUE ──────────────────────────────────────────────────
    "queue": {
        "keywords": ["queue","fifo","dequeue","enqueue","circular","priority","bfs"],
        "aim": "To implement a Queue data structure in Python using collections.deque and demonstrate FIFO operations.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Initialize an empty deque to serve as the queue."),
            ("Step 3", "ENQUEUE(x): Append element x to the rear of the queue."),
            ("Step 4", "DEQUEUE(): If queue is not empty, remove and return the front element. Else raise QueueUnderflow."),
            ("Step 5", "PEEK(): Return the front element without removing it."),
            ("Step 6", "isEmpty(): Return True if queue has no elements."),
            ("Step 7", "Display the queue state after each operation."),
            ("Step 8", "Stop."),
        ],
        "complexity": "Enqueue / Dequeue / Peek: O(1) using collections.deque  |  Space: O(n)",
        "code": '''\
from collections import deque


class Queue:
    """
    Queue — {topic}
    FIFO (First In, First Out) data structure.
    Uses collections.deque for O(1) operations at both ends.
    """
    def __init__(self):
        self._data = deque()

    # ── Core Operations ────────────────────────────────────────
    def enqueue(self, item):
        self._data.append(item)
        print(f"  Enqueued: {{item}}")

    def dequeue(self):
        if self.is_empty():
            raise IndexError("Queue Underflow — cannot dequeue from an empty queue.")
        item = self._data.popleft()
        print(f"  Dequeued: {{item}}")
        return item

    def peek(self):
        if self.is_empty():
            raise IndexError("Queue is empty.")
        return self._data[0]

    # ── Utility ────────────────────────────────────────────────
    def is_empty(self):
        return len(self._data) == 0

    def size(self):
        return len(self._data)

    def display(self):
        print("  Queue (front → rear):", list(self._data))


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    q = Queue()

    print("Enqueuing elements:")
    for val in [10, 20, 30]:
        q.enqueue(val)

    q.display()
    print(f"\\n  Front element (peek): {q.peek()}")

    print("\\nDequeuing elements:")
    q.dequeue()
    q.display()
''',
        "errors": [
            ("IndexError",      "Dequeuing from an empty queue",                       "Call is_empty() before dequeue()."),
            ("PerformanceBug",  "Using list.pop(0) which is O(n)",                     "Use collections.deque.popleft() which is O(1)."),
            ("AttributeError",  "Calling dequeue() on an uninitialized Queue object",  "Always instantiate: q = Queue() before use."),
        ],
        "output": "Enqueuing elements:\n  Enqueued: 10\n  Enqueued: 20\n  Enqueued: 30\n  Queue (front → rear): [10, 20, 30]\n\n  Front element (peek): 10\n\nDequeuing elements:\n  Dequeued: 10\n  Queue (front → rear): [20, 30]",
        "viva": [
            ("What does FIFO mean?",
             "First In, First Out — elements are removed in the same order they were added."),
            ("What is a circular queue?",
             "A queue where the rear pointer wraps around to the front, reusing freed slots efficiently."),
            ("What is a priority queue?",
             "A queue where each element has an associated priority; higher-priority elements are dequeued first."),
            ("Give real-world examples of queues.",
             "CPU scheduling, print spooler, ticket booking systems, and BFS graph traversal."),
            ("How does a deque differ from a regular queue?",
             "A deque (double-ended queue) supports insertion and deletion at both ends in O(1)."),
        ],
    },

    # ── TREE / BST ─────────────────────────────────────────────
    "tree": {
        "keywords": ["tree","binary","bst","avl","traversal","inorder","preorder","postorder","height","leaf"],
        "aim": "To implement a Binary Search Tree in Python and perform in-order, pre-order, and post-order traversals.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Define a TreeNode class with data, left, and right attributes."),
            ("Step 3", "Define a BST class with root initialized to None."),
            ("Step 4", "INSERT: Compare the new value with the current node. Go left if smaller, right if larger. Insert as a new leaf when None is reached."),
            ("Step 5", "IN-ORDER traversal: Recursively visit Left → Root → Right. This produces a sorted output."),
            ("Step 6", "PRE-ORDER traversal: Visit Root → Left → Right. Used for copying the tree."),
            ("Step 7", "POST-ORDER traversal: Visit Left → Right → Root. Used for tree deletion."),
            ("Step 8", "Display traversal results."),
            ("Step 9", "Stop."),
        ],
        "complexity": "Insert / Search: O(log n) average · O(n) worst case  |  Traversal: O(n)",
        "code": '''\
class TreeNode:
    """Represents a single node in the Binary Search Tree."""
    def __init__(self, data):
        self.data  = data
        self.left  = None
        self.right = None


class BST:
    """
    Binary Search Tree — {topic}
    Supports: insert, search, inorder, preorder, postorder
    """
    def __init__(self):
        self.root = None

    # ── Insertion ──────────────────────────────────────────────
    def insert(self, data):
        self.root = self._insert(self.root, data)

    def _insert(self, node, data):
        if node is None:
            return TreeNode(data)
        if data < node.data:
            node.left  = self._insert(node.left,  data)
        elif data > node.data:
            node.right = self._insert(node.right, data)
        return node                          # Ignore duplicates

    # ── Traversals ─────────────────────────────────────────────
    def inorder(self, node=None, _first=True):
        if _first: node = self.root
        if node:
            self.inorder(node.left,  False)
            print(node.data, end=" ")
            self.inorder(node.right, False)

    def preorder(self, node=None, _first=True):
        if _first: node = self.root
        if node:
            print(node.data, end=" ")
            self.preorder(node.left,  False)
            self.preorder(node.right, False)

    def postorder(self, node=None, _first=True):
        if _first: node = self.root
        if node:
            self.postorder(node.left,  False)
            self.postorder(node.right, False)
            print(node.data, end=" ")


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    bst = BST()
    for val in [50, 30, 70, 20, 40, 60, 80]:
        bst.insert(val)

    print("In-Order   (sorted):", end=" "); bst.inorder();   print()
    print("Pre-Order  (copy)  :", end=" "); bst.preorder();  print()
    print("Post-Order (delete):", end=" "); bst.postorder(); print()
''',
        "errors": [
            ("RecursionError", "Very deep unbalanced tree exceeds Python's recursion limit", "Use iterative traversal with an explicit stack."),
            ("AttributeError", "Accessing .data on a None node",                             "Always check 'if node' before accessing its attributes."),
            ("ValueError",     "Inserting duplicate values without a defined strategy",      "Decide upfront whether to allow, ignore, or handle duplicates."),
        ],
        "output": "In-Order   (sorted): 20 30 40 50 60 70 80 \nPre-Order  (copy)  : 50 30 20 40 70 60 80 \nPost-Order (delete): 20 40 30 60 80 70 50 ",
        "viva": [
            ("What is the BST property?",
             "For every node: all values in its left subtree are smaller, and all in its right subtree are larger."),
            ("What is tree height?",
             "The length of the longest path from the root to any leaf node."),
            ("Why does in-order traversal of a BST give a sorted sequence?",
             "Because it visits nodes in Left→Root→Right order, which respects the BST ordering property."),
            ("What is an AVL tree?",
             "A self-balancing BST where the height difference between left and right subtrees is at most 1."),
            ("What is the difference between a tree and a graph?",
             "A tree is an acyclic connected graph with exactly n nodes and n-1 edges."),
        ],
    },

    # ── GRAPH ──────────────────────────────────────────────────
    "graph": {
        "keywords": ["graph","bfs","dfs","dijkstra","shortest","adjacency","vertex","edge","undirected","directed"],
        "aim": "To implement Graph traversal algorithms (BFS and DFS) in Python using an adjacency list.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Represent the graph as an adjacency list (Python dictionary)."),
            ("Step 3", "BFS from start node:"),
            ("Step 3a", "  Enqueue start node. Mark it as visited."),
            ("Step 3b", "  While queue is not empty: dequeue a node, process it, enqueue all unvisited neighbors."),
            ("Step 4", "DFS from start node:"),
            ("Step 4a", "  Mark start node as visited. Process it."),
            ("Step 4b", "  Recursively visit each unvisited neighbor."),
            ("Step 5", "Output the traversal order for both BFS and DFS."),
            ("Step 6", "Stop."),
        ],
        "complexity": "BFS / DFS: O(V + E)  where V = vertices, E = edges  |  Space: O(V)",
        "code": '''\
from collections import deque


class Graph:
    """
    Graph — {topic}
    Undirected graph using adjacency list representation.
    Supports: add_edge, BFS, DFS
    """
    def __init__(self):
        self.adj = {}

    def add_edge(self, u, v):
        self.adj.setdefault(u, []).append(v)
        self.adj.setdefault(v, []).append(u)    # Undirected

    # ── Breadth-First Search ───────────────────────────────────
    def bfs(self, start):
        visited = {{start}}
        queue   = deque([start])
        order   = []

        while queue:
            node = queue.popleft()
            order.append(node)
            for neighbor in self.adj.get(node, []):
                if neighbor not in visited:
                    visited.add(neighbor)
                    queue.append(neighbor)
        return order

    # ── Depth-First Search ─────────────────────────────────────
    def dfs(self, start, visited=None):
        if visited is None:
            visited = set()
        visited.add(start)
        order = [start]
        for neighbor in self.adj.get(start, []):
            if neighbor not in visited:
                order += self.dfs(neighbor, visited)
        return order


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    g = Graph()
    edges = [(0,1),(0,2),(1,3),(1,4),(2,5),(2,6)]
    for u, v in edges:
        g.add_edge(u, v)

    print("BFS from node 0:", g.bfs(0))
    print("DFS from node 0:", g.dfs(0))
''',
        "errors": [
            ("KeyError",       "Accessing adj[node] when node has no edges added",   "Use adj.get(node, []) to return empty list as default."),
            ("RecursionError", "DFS on a very deep graph exceeds recursion limit",    "Convert DFS to an iterative version using an explicit stack."),
            ("InfiniteLoop",   "Forgetting to mark nodes as visited in BFS/DFS",     "Always add nodes to the visited set before enqueuing/recursing."),
        ],
        "output": "BFS from node 0: [0, 1, 2, 3, 4, 5, 6]\nDFS from node 0: [0, 1, 3, 4, 2, 5, 6]",
        "viva": [
            ("What is the difference between BFS and DFS?",
             "BFS explores nodes level by level using a queue; DFS goes as deep as possible using recursion or a stack."),
            ("When is BFS preferred over DFS?",
             "When finding the shortest path in an unweighted graph."),
            ("What is Dijkstra's algorithm used for?",
             "Finding shortest paths from a single source in a weighted graph with non-negative edge weights."),
            ("What is the difference between adjacency matrix and adjacency list?",
             "Matrix uses O(V²) space; list uses O(V+E) and is preferred for sparse graphs."),
            ("What is a spanning tree?",
             "A subgraph that includes all vertices with exactly V-1 edges and no cycles."),
        ],
    },

    # ── HASHING ────────────────────────────────────────────────
    "hashing": {
        "keywords": ["hash","dictionary","map","collision","chaining","probing","table"],
        "aim": "To implement a Hash Table in Python using chaining for collision resolution.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Initialize a hash table with a fixed number of buckets (e.g., 10)."),
            ("Step 3", "HASH FUNCTION: h(key) = hash(key) % table_size."),
            ("Step 4", "INSERT(key, value): Compute bucket index using h(key). Append the key-value pair to the bucket list."),
            ("Step 5", "COLLISION HANDLING: Multiple keys may map to the same bucket. Use chaining (list per bucket)."),
            ("Step 6", "SEARCH(key): Compute h(key) → scan the bucket list for the key → return value if found."),
            ("Step 7", "DELETE(key): Compute h(key) → remove the matching pair from the bucket list."),
            ("Step 8", "Display the hash table contents."),
            ("Step 9", "Stop."),
        ],
        "complexity": "Insert / Search / Delete: O(1) average · O(n) worst case  |  Space: O(n)",
        "code": '''\
class HashTable:
    """
    Hash Table — {topic}
    Collision resolution via chaining (list per bucket).
    """
    def __init__(self, size=10):
        self.size  = size
        self.table = [[] for _ in range(size)]

    # ── Hash Function ──────────────────────────────────────────
    def _hash(self, key):
        return hash(key) % self.size

    # ── Insert ─────────────────────────────────────────────────
    def insert(self, key, value):
        idx = self._hash(key)
        for pair in self.table[idx]:
            if pair[0] == key:           # Update existing key
                pair[1] = value
                return
        self.table[idx].append([key, value])
        print(f"  Inserted ({{key}}: {{value}}) → bucket {{idx}}")

    # ── Search ─────────────────────────────────────────────────
    def search(self, key):
        idx = self._hash(key)
        for pair in self.table[idx]:
            if pair[0] == key:
                return pair[1]
        return None                      # Key not found

    # ── Delete ─────────────────────────────────────────────────
    def delete(self, key):
        idx = self._hash(key)
        self.table[idx] = [p for p in self.table[idx] if p[0] != key]
        print(f"  Deleted key: {{key}}")

    # ── Display ────────────────────────────────────────────────
    def display(self):
        print("  Hash Table:")
        for i, bucket in enumerate(self.table):
            if bucket:
                print(f"    Bucket {{i}}: {{bucket}}")


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    ht = HashTable()
    ht.insert("name", "Alice")
    ht.insert("age",  25)
    ht.insert("city", "Chennai")
    ht.display()
    print(f"\\n  Search 'name': {ht.search('name')}")
    ht.delete("age")
    print("\\n  After deleting 'age':")
    ht.display()
''',
        "errors": [
            ("KeyError",    "Accessing a key that does not exist in the table",  "Check if search() returns None before using the result."),
            ("TypeError",   "Using an unhashable type (e.g., list) as a key",   "Only use immutable types — str, int, or tuple — as keys."),
            ("LogicError",  "Overwriting values without checking for existing key", "Scan the bucket for duplicate keys before appending."),
        ],
        "output": "  Inserted (name: Alice) → bucket 3\n  Inserted (age: 25) → bucket 7\n  Inserted (city: Chennai) → bucket 1\n  Hash Table:\n    Bucket 1: [['city', 'Chennai']]\n    Bucket 3: [['name', 'Alice']]\n    Bucket 7: [['age', 25]]\n\n  Search 'name': Alice\n  Deleted key: age",
        "viva": [
            ("What is a hash function?",
             "A function that maps a key to a fixed-size integer index in the hash table."),
            ("What is a collision in hashing?",
             "When two different keys produce the same hash index."),
            ("Compare chaining and open addressing.",
             "Chaining stores collisions in a linked list per bucket; open addressing probes for the next available slot."),
            ("Why is a prime number preferred as table size?",
             "Prime sizes reduce clustering and distribute keys more uniformly across buckets."),
            ("What is load factor?",
             "The ratio of stored elements to table size; a high load factor increases collision probability."),
        ],
    },

    # ── DEFAULT (catch-all) ────────────────────────────────────
    "_default": {
        "aim": "To implement and study {topic} in Python with practical examples.",
        "algorithm": [
            ("Step 1", "Start the process."),
            ("Step 2", "Clearly define the problem statement and understand the requirements."),
            ("Step 3", "Identify the inputs and the expected outputs."),
            ("Step 4", "Design the solution logic step by step."),
            ("Step 5", "Implement the solution in Python with proper comments."),
            ("Step 6", "Test the program with sample inputs and verify outputs."),
            ("Step 7", "Handle edge cases and error conditions."),
            ("Step 8", "Document the code for readability."),
            ("Step 9", "Stop."),
        ],
        "complexity": "Time Complexity: O(n) — depends on implementation\nSpace Complexity: O(n) auxiliary",
        "code": '''\
def solve(data):
    """
    {topic} — Python Implementation
    Input : data — list of input elements
    Output: result — processed output
    """
    result = []

    for item in data:
        # ── Core processing logic ─────────────────────────────
        processed = item          # Replace with actual logic
        result.append(processed)

    return result


def display(label, value):
    """Helper to print labelled output."""
    print(f"  {label:<12}: {{value}}")


# ─── Driver Code ───────────────────────────────────────────────
if __name__ == "__main__":
    sample = [1, 2, 3, 4, 5]
    display("Input", sample)

    output = solve(sample)
    display("Output", output)

    print("\\n  Process completed successfully.")
''',
        "errors": [
            ("SyntaxError",      "Missing colon (:) after if/for/def/class",         "Every control-flow header must end with a colon."),
            ("IndentationError", "Mixing tabs and spaces, or wrong indent level",     "Use 4 spaces consistently; never mix tabs and spaces."),
            ("NameError",        "Using a variable before it is assigned a value",    "Define all variables before referencing them."),
        ],
        "output": "  Input       : [1, 2, 3, 4, 5]\n  Output      : [1, 2, 3, 4, 5]\n\n  Process completed successfully.",
        "viva": [
            ("What is Python's primary dynamic array structure?",
             "The built-in list — supports dynamic resizing with O(1) amortized append."),
            ("Difference between mutable and immutable types?",
             "Mutable types (list, dict, set) can be modified in place; immutable types (int, str, tuple) cannot."),
            ("Explain Python's garbage collection.",
             "Python uses reference counting combined with a cyclic garbage collector to free unused memory."),
            ("What are Python decorators?",
             "Functions that wrap another function to modify its behaviour without changing its source code."),
            ("What is the GIL?",
             "The Global Interpreter Lock — ensures only one thread executes Python bytecode at a time in CPython."),
        ],
    },
}


class AIEngine:
    """Template-based content engine — 100% free, no API key needed."""

    def _get_topic_key(self, topic: str) -> str:
        t = topic.lower()
        for key, data in CONTENT_DB.items():
            if key == "_default":
                continue
            for kw in data.get("keywords", []):
                if kw in t:
                    return key
        return "_default"

    def _func_name(self, topic: str) -> str:
        words = re.findall(r'[A-Za-z]+', topic)
        if not words:
            return "Solution"
        return "_".join(w.lower() for w in words[:3])

    def generate(self, topic: str) -> dict:
        key  = self._get_topic_key(topic)
        data = CONTENT_DB[key]
        fn   = self._func_name(topic)

        aim       = data["aim"].replace("{topic}", topic)
        algo      = data["algorithm"]
        # Replace only {topic} and {func_name}, leave all other {} untouched
        code = data["code"].replace("{topic}", topic).replace("{func_name}", fn)
        errors    = data["errors"]
        output    = data["output"]
        viva      = data["viva"]
        complexity = data["complexity"]

        return {
            "aim":        aim,
            "algorithm":  algo,
            "complexity": complexity,
            "code":       code,
            "errors":     errors,
            "output":     output,
            "viva":       viva,
        }


# ═══════════════════════════════════════════════════════════════
#  FLOWCHART GENERATOR
# ═══════════════════════════════════════════════════════════════

class FlowchartGen:
    def generate(self, topic: str, steps: list, outdir: str) -> str:
        fname = f"fc_{uuid.uuid4().hex[:8]}"
        dot = graphviz.Digraph(
            name=fname, format="png",
            graph_attr={"rankdir":"TB","bgcolor":"white","fontname":"Helvetica","pad":"0.6","nodesep":"0.5","ranksep":"0.6","splines":"curved"},
            node_attr={"fontname":"Helvetica","fontsize":"11","style":"filled","penwidth":"1.5"},
            edge_attr={"fontname":"Helvetica","fontsize":"10","penwidth":"1.5","arrowsize":"0.8"},
        )

        # START node
        dot.node("start", "START", shape="oval", fillcolor="#256af4", fontcolor="white", fontsize="13", penwidth="2")

        # Filter out START/STOP from steps
        real = [(s, d) for s, d in steps if s.upper() not in ("START","STOP") and "stop" not in s.lower() and "start" not in s.lower()]

        # Find a decision step
        dec_idx = None
        for i, (s, d) in enumerate(real):
            if any(k in d.lower() for k in ["if","while","compare","check","≤","==","<",">","is "]):
                dec_idx = i
                break

        prev = "start"
        for i, (label, desc) in enumerate(real):
            nid = f"n{i}"
            text = textwrap.fill(desc, 32)
            is_dec = (i == dec_idx)
            if is_dec:
                dot.node(nid, text, shape="diamond", fillcolor="#f59e0b", fontcolor="white")
                dot.edge(prev, nid)
                next_id = f"n{i+1}" if i+1 < len(real) else "stop"
                dot.edge(nid, next_id, xlabel="Yes")
                dot.edge(nid, "stop",  xlabel="No", style="dashed")
                prev = next_id
            else:
                dot.node(nid, text, shape="box", fillcolor="#1e3a5f", fontcolor="white")
                dot.edge(prev, nid)
                prev = nid

        # STOP node
        dot.node("stop", "STOP", shape="oval", fillcolor="#ef4444", fontcolor="white", fontsize="13", penwidth="2")
        if prev != "stop":
            dot.edge(prev, "stop")

        out = os.path.join(outdir, fname)
        dot.render(out, cleanup=True)
        return out + ".png"


# ═══════════════════════════════════════════════════════════════
#  DIAGRAM GENERATOR
# ═══════════════════════════════════════════════════════════════

class DiagramGen:
    DIAGRAMS = {
        "sort":    [("Unsorted Input","Comparator"),("Comparator","Swap Module"),("Swap Module","Iteration Control"),("Iteration Control","Comparator"),("Iteration Control","Sorted Output")],
        "search":  [("Input Array","Bounds Check"),("Bounds Check","Mid Calculation"),("Mid Calculation","Comparator"),("Comparator","Found"),("Comparator","Adjust Bounds"),("Adjust Bounds","Bounds Check")],
        "linked":  [("Head Pointer","Node 1"),("Node 1","Node 2"),("Node 2","Node 3"),("Node 3","NULL")],
        "stack":   [("Push(x)","Top of Stack"),("Top of Stack","Element N"),("Element N","..."),("...","Element 1 (Bottom)"),("Pop()","Top of Stack")],
        "queue":   [("Enqueue(x)","Rear"),("Rear","Element C"),("Element C","Element B"),("Element B","Element A"),("Element A","Front"),("Front","Dequeue()")],
        "tree":    [("Root","Left Subtree"),("Root","Right Subtree"),("Left Subtree","Left-Left"),("Left Subtree","Left-Right"),("Right Subtree","Right-Left"),("Right Subtree","Right-Right")],
        "graph":   [("Vertex A","Vertex B"),("Vertex A","Vertex C"),("Vertex B","Vertex D"),("Vertex C","Vertex D"),("Vertex D","Vertex E")],
        "hash":    [("Key Input","Hash Function"),("Hash Function","Bucket 0"),("Hash Function","Bucket 1"),("Hash Function","Bucket 2"),("Bucket 1","Chain (Collision)")],
    }
    COLORS = ["#256af4","#7c3aed","#059669","#d97706","#dc2626","#0891b2","#be185d","#065f46"]

    def generate(self, topic: str, outdir: str) -> str:
        t = topic.lower()
        edges, title = None, f"System Diagram — {topic}"
        for key, e in self.DIAGRAMS.items():
            if key in t:
                edges = e
                title = f"{topic.title()} — Data Flow Diagram"
                break
        if not edges:
            edges = [("User Input","Validation"),("Validation","Processing Engine"),("Processing Engine","Algorithm Core"),("Algorithm Core","Output Formatter"),("Output Formatter","Result Display")]

        fname = f"dg_{uuid.uuid4().hex[:8]}"
        all_nodes = list(dict.fromkeys(n for e in edges for n in e))
        cmap = {n: self.COLORS[i % len(self.COLORS)] for i, n in enumerate(all_nodes)}

        dot = graphviz.Digraph(
            name=fname, format="png",
            graph_attr={"rankdir":"LR","bgcolor":"white","label":title,"labelfontsize":"14","fontname":"Helvetica","pad":"0.5","nodesep":"0.5","ranksep":"0.7"},
            node_attr={"fontname":"Helvetica","fontsize":"11","style":"filled,rounded","shape":"box","penwidth":"1.5"},
            edge_attr={"fontname":"Helvetica","fontsize":"10","arrowsize":"0.8","penwidth":"1.5"},
        )

        for node in all_nodes:
            nid = re.sub(r'[^A-Za-z0-9_]','_', node)
            dot.node(nid, node, fillcolor=cmap[node], fontcolor="white")
        for src, dst in edges:
            sid = re.sub(r'[^A-Za-z0-9_]','_', src)
            did = re.sub(r'[^A-Za-z0-9_]','_', dst)
            dot.edge(sid, did)

        out = os.path.join(outdir, fname)
        dot.render(out, cleanup=True)
        return out + ".png"


# ═══════════════════════════════════════════════════════════════
#  WORD DOCUMENT BUILDER
# ═══════════════════════════════════════════════════════════════

class DocBuilder:

    def _shd(self, cell, hex_color):
        tcPr = cell._tc.get_or_add_tcPr()
        shd  = OxmlElement("w:shd")
        shd.set(qn("w:val"),  "clear")
        shd.set(qn("w:color"),"auto")
        shd.set(qn("w:fill"), hex_color)
        tcPr.append(shd)

    def _rgb(self, h):
        return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

    def _heading(self, doc, text, level=1, color="0a0e17"):
        h = doc.add_heading(level=level)
        h.clear()
        r = h.add_run(text)
        r.font.color.rgb = self._rgb(color)
        r.font.bold = True
        return h

    def _page_break(self, doc):
        doc.add_page_break()

    # ── Cover Page ─────────────────────────────────────────────
    def _cover(self, doc, meta):
        # Institute name
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(meta.get("school","INSTITUTION"))
        r.font.size = Pt(20); r.font.bold = True
        r.font.color.rgb = self._rgb("0a0e17")

        if meta.get("campus"):
            c = doc.add_paragraph(meta["campus"])
            c.alignment = WD_ALIGN_PARAGRAPH.CENTER
            c.runs[0].font.size = Pt(13)

        doc.add_paragraph()

        title_p = doc.add_paragraph()
        title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        tr = title_p.add_run("LAB RECORD")
        tr.font.size = Pt(26); tr.font.bold = True
        tr.font.color.rgb = self._rgb("256af4")

        doc.add_paragraph()

        # Info table
        fields = [
            ("Academic Year",   meta.get("academic_year","")),
            ("Subject Name",    meta.get("subject_name","")),
            ("Subject Code",    meta.get("subject_code","")),
            ("Semester",        meta.get("semester","")),
            ("Program",         meta.get("program","")),
            ("Branch",          meta.get("branch","")),
            ("Specialization",  meta.get("specialization","")),
            ("Date",            meta.get("date","")),
            ("Experiment Name", meta.get("experiment_name","")),
            ("Experiment No.",  meta.get("experiment_no","")),
        ]
        tbl = doc.add_table(rows=len(fields), cols=2)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, (label, val) in enumerate(fields):
            c1, c2 = tbl.rows[i].cells
            self._shd(c1, "1e3a5f")
            r1 = c1.paragraphs[0].add_run(label)
            r1.font.color.rgb = RGBColor(255,255,255); r1.font.bold = True
            c2.paragraphs[0].add_run(str(val))
        for row in tbl.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # ── Algorithm ──────────────────────────────────────────────
    def _algo(self, doc, content):
        self._heading(doc, "ALGORITHM / PSEUDO CODE", 1, "256af4")

        p = doc.add_paragraph()
        p.add_run("AIM: ").bold = True
        p.add_run(content["aim"])

        doc.add_paragraph()
        self._heading(doc, "Steps:", 2, "1e3a5f")
        for label, desc in content["algorithm"]:
            step_p = doc.add_paragraph()
            step_p.paragraph_format.left_indent = Inches(0.3)
            step_p.add_run(f"{label}: ").font.bold = True
            step_p.runs[-1].font.color.rgb = self._rgb("256af4")
            step_p.add_run(desc)

        doc.add_paragraph()
        self._heading(doc, "Complexity:", 2, "1e3a5f")
        for line in content["complexity"].split("\n"):
            doc.add_paragraph(line)

    # ── Code ───────────────────────────────────────────────────
    def _code(self, doc, code):
        self._heading(doc, "PYTHON PROGRAM", 1, "256af4")
        for line in code.split("\n"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.3)
            r = p.add_run(line)
            r.font.name = "Courier New"; r.font.size = Pt(9)

    # ── Errors ─────────────────────────────────────────────────
    def _errors(self, doc, errors):
        self._heading(doc, "COMPILATION ERROR DETECTION", 1, "256af4")
        tbl = doc.add_table(rows=1+len(errors), cols=3)
        tbl.style = "Table Grid"
        for i, h in enumerate(["Error Type","Cause","Fix / Solution"]):
            self._shd(tbl.rows[0].cells[i], "1e3a5f")
            r = tbl.rows[0].cells[i].paragraphs[0].add_run(h)
            r.font.color.rgb = RGBColor(255,255,255); r.font.bold = True
        for i, (etype, cause, fix) in enumerate(errors, 1):
            row = tbl.rows[i]
            row.cells[0].paragraphs[0].add_run(etype).font.bold = True
            row.cells[1].paragraphs[0].add_run(cause)
            row.cells[2].paragraphs[0].add_run(fix)

    # ── Output ─────────────────────────────────────────────────
    def _output(self, doc, output):
        self._heading(doc, "PROGRAM OUTPUT", 1, "256af4")
        for line in output.split("\n"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.3)
            r = p.add_run(line)
            r.font.name = "Courier New"; r.font.size = Pt(10)

    # ── Viva ───────────────────────────────────────────────────
    def _viva(self, doc, viva):
        self._heading(doc, "VIVA QUESTIONS", 1, "256af4")
        for i, (q, a) in enumerate(viva, 1):
            qp = doc.add_paragraph()
            qp.add_run(f"Q{i}. {q}").bold = True
            ap = doc.add_paragraph()
            ap.paragraph_format.left_indent = Inches(0.3)
            ap.add_run(f"Ans: {a}")
            doc.add_paragraph()

    # ── Image helper ───────────────────────────────────────────
    def _img(self, doc, path, caption):
        if path and os.path.exists(path):
            try:
                doc.add_picture(path, width=Inches(5.5))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp = doc.add_paragraph(caption)
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp.runs[0].font.italic = True
                cp.runs[0].font.size   = Pt(10)
            except Exception as e:
                doc.add_paragraph(f"[Image unavailable: {e}]")

    # ── Main Build ─────────────────────────────────────────────
    def build(self, meta, content, sections, fc_path=None, dg_path=None):
        doc = Document()
        sec = doc.sections[0]
        sec.top_margin    = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin   = Cm(2.5)
        sec.right_margin  = Cm(2.0)

        self._cover(doc, meta)
        self._page_break(doc)

        # Experiment title
        tp = doc.add_paragraph()
        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        tr = tp.add_run(f"Experiment: {meta.get('experiment_name','')}")
        tr.font.bold = True; tr.font.size = Pt(16)
        tr.font.color.rgb = self._rgb("0a0e17")
        doc.add_paragraph()

        if "algorithm" in sections:
            self._algo(doc, content)
            self._page_break(doc)

        if "flowchart" in sections:
            self._heading(doc, "FLOWCHART", 1, "256af4")
            self._img(doc, fc_path, "Figure: Flowchart")
            self._page_break(doc)

        if "diagram" in sections:
            self._heading(doc, "SYSTEM / WORKFLOW DIAGRAM", 1, "256af4")
            self._img(doc, dg_path, "Figure: System Diagram")
            self._page_break(doc)

        if "code" in sections:
            self._code(doc, content["code"])
            self._page_break(doc)

        if "errors" in sections:
            self._errors(doc, content["errors"])
            self._page_break(doc)

        if "output" in sections:
            self._output(doc, content["output"])
            self._page_break(doc)

        if "viva" in sections:
            self._viva(doc, content["viva"])

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return buf.read()


# ═══════════════════════════════════════════════════════════════
#  FLASK ROUTES
# ═══════════════════════════════════════════════════════════════

engine   = AIEngine()
fc_gen   = FlowchartGen()
dg_gen   = DiagramGen()
doc_bld  = DocBuilder()


@app.route("/")
def index():
    today = datetime.date.today().strftime("%Y-%m-%d")
    return render_template("index.html", today=today)


@app.route("/preview", methods=["POST"])
def preview():
    """Return all generated content as JSON for live preview."""
    data    = request.get_json()
    topic   = data.get("experiment_topic") or data.get("experiment_name","algorithm")
    content = engine.generate(topic)
    return jsonify({"ok": True, "topic": topic, "content": content})


@app.route("/generate", methods=["POST"])
def generate():
    """Generate Word document and return as download."""
    data = request.get_json()

    meta = {k: data.get(k,"") for k in [
        "school","campus","academic_year","subject_name","subject_code",
        "semester","program","branch","specialization","date",
        "experiment_name","experiment_no","experiment_topic",
    ]}

    sections = data.get("sections", [])
    topic    = meta["experiment_topic"] or meta["experiment_name"]
    content  = engine.generate(topic)

    fc_path = dg_path = None
    with tempfile.TemporaryDirectory() as tmpdir:
        if "flowchart" in sections:
            try:
                fc_path = fc_gen.generate(topic, content["algorithm"], tmpdir)
            except Exception as e:
                print(f"Flowchart error: {e}")

        if "diagram" in sections:
            try:
                dg_path = dg_gen.generate(topic, tmpdir)
            except Exception as e:
                print(f"Diagram error: {e}")

        doc_bytes = doc_bld.build(meta, content, sections, fc_path, dg_path)

    safe  = re.sub(r'[^\w\-]','', topic.replace(' ','_')) or "lab_record"
    fname = f"{safe}_lab_record.docx"

    return send_file(
        io.BytesIO(doc_bytes),
        as_attachment=True,
        download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)

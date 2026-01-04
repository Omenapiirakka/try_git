# Algorithms Interview Cheat Sheet
## TypeScript Implementations with Comments

---

## Table of Contents

1. [Sorting Algorithms](#1-sorting-algorithms)
2. [Searching](#2-searching)
3. [Two Pointers](#3-two-pointers)
4. [Sliding Window](#4-sliding-window)
5. [Linked List](#5-linked-list)
6. [Binary Trees](#6-binary-trees)
7. [Graphs](#7-graphs)
8. [Dynamic Programming](#8-dynamic-programming)
9. [Backtracking](#9-backtracking)
10. [Data Structures](#10-data-structures)
11. [Stack & Queue Problems](#11-stack--queue-problems)
12. [Intervals](#12-intervals)
13. [Bit Manipulation](#13-bit-manipulation)
14. [Matrix Operations](#14-matrix-operations)
15. [Common Utilities](#15-common-utilities)
16. [TypeScript / JavaScript Quick Reference](#16-typescript--javascript-quick-reference)

---

## 1. Sorting Algorithms

### Quick Sort
**O(n log n) avg, O(n²) worst** — Divide & conquer, in-place partitioning around pivot

```typescript
function quickSort(arr: number[], lo = 0, hi = arr.length - 1): number[] {
  if (lo < hi) {
    // Partition: elements <= pivot go left, > pivot go right
    const pivot = arr[hi];           // Use last element as pivot
    let i = lo - 1;                  // Index of smaller element boundary
    
    for (let j = lo; j < hi; j++) {
      if (arr[j] <= pivot) {
        i++;
        [arr[i], arr[j]] = [arr[j], arr[i]];  // Swap to left side
      }
    }
    [arr[i + 1], arr[hi]] = [arr[hi], arr[i + 1]];  // Place pivot in correct position
    const p = i + 1;                 // Pivot's final index
    
    quickSort(arr, lo, p - 1);       // Recursively sort left partition
    quickSort(arr, p + 1, hi);       // Recursively sort right partition
  }
  return arr;
}
```

### Merge Sort
**O(n log n) always** — Stable sort, requires O(n) auxiliary space

```typescript
function mergeSort(arr: number[]): number[] {
  if (arr.length <= 1) return arr;   // Base case: single element is sorted
  
  const mid = Math.floor(arr.length / 2);
  const left = mergeSort(arr.slice(0, mid));   // Sort left half
  const right = mergeSort(arr.slice(mid));     // Sort right half
  
  // Merge two sorted arrays
  const result: number[] = [];
  let i = 0, j = 0;
  while (i < left.length && j < right.length) {
    result.push(left[i] < right[j] ? left[i++] : right[j++]);
  }
  return [...result, ...left.slice(i), ...right.slice(j)];  // Append remaining
}
```

### Heap Sort
**O(n log n) always** — In-place, not stable, uses max-heap property

```typescript
function heapSort(arr: number[]): number[] {
  const n = arr.length;
  
  // Heapify subtree rooted at index i
  const heapify = (size: number, i: number) => {
    let largest = i;
    const left = 2 * i + 1, right = 2 * i + 2;
    
    if (left < size && arr[left] > arr[largest]) largest = left;
    if (right < size && arr[right] > arr[largest]) largest = right;
    
    if (largest !== i) {
      [arr[i], arr[largest]] = [arr[largest], arr[i]];
      heapify(size, largest);  // Recursively heapify affected subtree
    }
  };
  
  // Build max heap (start from last non-leaf node)
  for (let i = Math.floor(n / 2) - 1; i >= 0; i--) heapify(n, i);
  
  // Extract elements one by one
  for (let i = n - 1; i > 0; i--) {
    [arr[0], arr[i]] = [arr[i], arr[0]];  // Move max to end
    heapify(i, 0);  // Heapify reduced heap
  }
  return arr;
}
```

---

## 2. Searching

### Binary Search
**O(log n)** — Array must be sorted. Returns index or -1 if not found

```typescript
function binarySearch(arr: number[], target: number): number {
  let lo = 0, hi = arr.length - 1;
  
  while (lo <= hi) {
    const mid = Math.floor((lo + hi) / 2);  // Avoid overflow: lo + (hi - lo) / 2
    
    if (arr[mid] === target) return mid;    // Found target
    arr[mid] < target ? lo = mid + 1 : hi = mid - 1;  // Narrow search range
  }
  return -1;  // Target not found
}
```

### Binary Search - First/Last Position
**O(log n)** — Find first or last occurrence when duplicates exist

```typescript
function findFirst(arr: number[], target: number): number {
  let lo = 0, hi = arr.length - 1, result = -1;
  
  while (lo <= hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (arr[mid] === target) {
      result = mid;      // Record position
      hi = mid - 1;      // Keep searching left for earlier occurrence
    } else if (arr[mid] < target) lo = mid + 1;
    else hi = mid - 1;
  }
  return result;
}

function findLast(arr: number[], target: number): number {
  let lo = 0, hi = arr.length - 1, result = -1;
  
  while (lo <= hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (arr[mid] === target) {
      result = mid;      // Record position
      lo = mid + 1;      // Keep searching right for later occurrence
    } else if (arr[mid] < target) lo = mid + 1;
    else hi = mid - 1;
  }
  return result;
}
```

### Lower/Upper Bound
**O(log n)** — Lower bound: first element >= target. Upper bound: first element > target

```typescript
function lowerBound(arr: number[], target: number): number {
  let lo = 0, hi = arr.length;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    arr[mid] < target ? lo = mid + 1 : hi = mid;  // Find first >= target
  }
  return lo;  // Returns arr.length if all elements < target
}

function upperBound(arr: number[], target: number): number {
  let lo = 0, hi = arr.length;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    arr[mid] <= target ? lo = mid + 1 : hi = mid;  // Find first > target
  }
  return lo;
}
```

---

## 3. Two Pointers

### Two Sum (Sorted Array)
**O(n)** — Find pair that sums to target using opposite-direction pointers

```typescript
function twoSum(arr: number[], target: number): [number, number] | null {
  let l = 0, r = arr.length - 1;
  
  while (l < r) {
    const sum = arr[l] + arr[r];
    if (sum === target) return [l, r];  // Found pair
    sum < target ? l++ : r--;           // Adjust pointers based on sum
  }
  return null;  // No pair found
}
```

### Three Sum
**O(n²)** — Find all unique triplets that sum to zero

```typescript
function threeSum(nums: number[]): number[][] {
  nums.sort((a, b) => a - b);  // Sort for two-pointer technique
  const result: number[][] = [];
  
  for (let i = 0; i < nums.length - 2; i++) {
    if (i > 0 && nums[i] === nums[i - 1]) continue;  // Skip duplicates
    
    let l = i + 1, r = nums.length - 1;
    while (l < r) {
      const sum = nums[i] + nums[l] + nums[r];
      if (sum === 0) {
        result.push([nums[i], nums[l], nums[r]]);
        while (l < r && nums[l] === nums[l + 1]) l++;  // Skip duplicates
        while (l < r && nums[r] === nums[r - 1]) r--;
        l++; r--;
      } else sum < 0 ? l++ : r--;
    }
  }
  return result;
}
```

### Remove Duplicates
**O(n)** — In-place using slow/fast pointers, returns new length

```typescript
function removeDuplicates(arr: number[]): number {
  if (arr.length === 0) return 0;
  
  let slow = 0;  // Points to last unique element
  for (let fast = 1; fast < arr.length; fast++) {
    if (arr[fast] !== arr[slow]) {
      arr[++slow] = arr[fast];  // Copy unique element forward
    }
  }
  return slow + 1;  // Length of unique elements
}
```

### Valid Palindrome
**O(n)** — Two pointers from both ends, ignoring non-alphanumeric

```typescript
function isPalindrome(s: string): boolean {
  s = s.toLowerCase().replace(/[^a-z0-9]/g, '');  // Normalize string
  let l = 0, r = s.length - 1;
  
  while (l < r) {
    if (s[l++] !== s[r--]) return false;  // Mismatch found
  }
  return true;
}
```

### Container With Most Water
**O(n)** — Find two lines that form container with most water

```typescript
function maxArea(height: number[]): number {
  let l = 0, r = height.length - 1, maxWater = 0;
  
  while (l < r) {
    // Area = width * min height
    const water = (r - l) * Math.min(height[l], height[r]);
    maxWater = Math.max(maxWater, water);
    
    // Move pointer with smaller height (greedy: keep taller line)
    height[l] < height[r] ? l++ : r--;
  }
  return maxWater;
}
```

---

## 4. Sliding Window

### Max Sum Subarray (Fixed Size)
**O(n)** — Find maximum sum of k consecutive elements

```typescript
function maxSumSubarray(arr: number[], k: number): number {
  // Initialize window with first k elements
  let windowSum = arr.slice(0, k).reduce((a, b) => a + b, 0);
  let maxSum = windowSum;
  
  // Slide window: add right element, remove left element
  for (let i = k; i < arr.length; i++) {
    windowSum += arr[i] - arr[i - k];  // O(1) window update
    maxSum = Math.max(maxSum, windowSum);
  }
  return maxSum;
}
```

### Longest Substring Without Repeating
**O(n)** — Variable size window with character position tracking

```typescript
function lengthOfLongestSubstring(s: string): number {
  const seen = new Map<string, number>();  // char -> last index
  let maxLen = 0, start = 0;
  
  for (let end = 0; end < s.length; end++) {
    // If char seen and within current window, shrink window
    if (seen.has(s[end]) && seen.get(s[end])! >= start) {
      start = seen.get(s[end])! + 1;  // Move start past duplicate
    }
    seen.set(s[end], end);  // Update last seen position
    maxLen = Math.max(maxLen, end - start + 1);
  }
  return maxLen;
}
```

### Minimum Window Substring
**O(n)** — Find smallest substring containing all characters of t

```typescript
function minWindow(s: string, t: string): string {
  const need = new Map<string, number>();  // Required character counts
  for (const c of t) need.set(c, (need.get(c) || 0) + 1);
  
  let have = 0, required = need.size;  // Track satisfied characters
  let minLen = Infinity, minStart = 0;
  const window = new Map<string, number>();
  
  let l = 0;
  for (let r = 0; r < s.length; r++) {
    // Expand window
    const c = s[r];
    window.set(c, (window.get(c) || 0) + 1);
    if (need.has(c) && window.get(c) === need.get(c)) have++;
    
    // Contract window while valid
    while (have === required) {
      if (r - l + 1 < minLen) {
        minLen = r - l + 1;
        minStart = l;
      }
      const d = s[l];
      window.set(d, window.get(d)! - 1);
      if (need.has(d) && window.get(d)! < need.get(d)!) have--;
      l++;
    }
  }
  return minLen === Infinity ? '' : s.substring(minStart, minStart + minLen);
}
```

---

## 5. Linked List

### ListNode Definition

```typescript
class ListNode {
  val: number;
  next: ListNode | null = null;
  constructor(val: number) { this.val = val; }
}
```

### Reverse Linked List
**O(n)** — Iterative approach, O(1) space

```typescript
function reverseList(head: ListNode | null): ListNode | null {
  let prev: ListNode | null = null, curr = head;
  
  while (curr) {
    const next = curr.next;  // Save next node
    curr.next = prev;        // Reverse pointer
    prev = curr;             // Move prev forward
    curr = next;             // Move curr forward
  }
  return prev;  // New head
}
```

### Detect Cycle (Floyd's Algorithm)
**O(n) time, O(1) space** — Fast pointer moves 2x, slow pointer 1x. They meet if cycle exists

```typescript
function hasCycle(head: ListNode | null): boolean {
  let slow = head, fast = head;
  
  while (fast?.next) {
    slow = slow!.next;       // Move 1 step
    fast = fast.next.next;   // Move 2 steps
    if (slow === fast) return true;  // Pointers meet = cycle
  }
  return false;
}
```

### Find Cycle Start
**O(n)** — After detecting cycle, reset one pointer to head. They meet at cycle start

```typescript
function detectCycle(head: ListNode | null): ListNode | null {
  let slow = head, fast = head;
  
  while (fast?.next) {
    slow = slow!.next;
    fast = fast.next.next;
    if (slow === fast) {
      slow = head;  // Reset slow to head
      while (slow !== fast) {
        slow = slow!.next;
        fast = fast!.next;  // Both move 1 step now
      }
      return slow;  // Cycle start
    }
  }
  return null;
}
```

### Find Middle Node
**O(n)** — Returns second middle if even length

```typescript
function findMiddle(head: ListNode | null): ListNode | null {
  let slow = head, fast = head;
  
  while (fast?.next) {
    slow = slow!.next;
    fast = fast.next.next;
  }
  return slow;  // Slow is at middle when fast reaches end
}
```

### Merge Two Sorted Lists
**O(n + m)** — Create new sorted list from two sorted lists

```typescript
function mergeTwoLists(l1: ListNode | null, l2: ListNode | null): ListNode | null {
  const dummy = new ListNode(0);  // Dummy head simplifies logic
  let curr = dummy;
  
  while (l1 && l2) {
    if (l1.val < l2.val) {
      curr.next = l1;
      l1 = l1.next;
    } else {
      curr.next = l2;
      l2 = l2.next;
    }
    curr = curr.next;
  }
  curr.next = l1 || l2;  // Append remaining
  return dummy.next;
}
```

---

## 6. Binary Trees

### TreeNode Definition

```typescript
class TreeNode {
  val: number;
  left: TreeNode | null = null;
  right: TreeNode | null = null;
  constructor(val: number) { this.val = val; }
}
```

### DFS Traversals
**O(n)** — Inorder (L-Root-R), Preorder (Root-L-R), Postorder (L-R-Root)

```typescript
function inorder(root: TreeNode | null, res: number[] = []): number[] {
  if (root) {
    inorder(root.left, res);   // Left subtree
    res.push(root.val);        // Process node
    inorder(root.right, res);  // Right subtree
  }
  return res;
}

function preorder(root: TreeNode | null, res: number[] = []): number[] {
  if (root) {
    res.push(root.val);         // Process node first
    preorder(root.left, res);
    preorder(root.right, res);
  }
  return res;
}

function postorder(root: TreeNode | null, res: number[] = []): number[] {
  if (root) {
    postorder(root.left, res);
    postorder(root.right, res);
    res.push(root.val);         // Process node last
  }
  return res;
}
```

### Iterative Inorder Traversal
**O(n)** — Using explicit stack instead of recursion

```typescript
function inorderIterative(root: TreeNode | null): number[] {
  const result: number[] = [], stack: TreeNode[] = [];
  let curr = root;
  
  while (curr || stack.length) {
    while (curr) {
      stack.push(curr);    // Go left as far as possible
      curr = curr.left;
    }
    curr = stack.pop()!;   // Process node
    result.push(curr.val);
    curr = curr.right;     // Move to right subtree
  }
  return result;
}
```

### BFS / Level Order
**O(n)** — Returns levels as 2D array using queue

```typescript
function levelOrder(root: TreeNode | null): number[][] {
  if (!root) return [];
  const result: number[][] = [], queue: TreeNode[] = [root];
  
  while (queue.length) {
    const level: number[] = [], size = queue.length;
    
    for (let i = 0; i < size; i++) {
      const node = queue.shift()!;
      level.push(node.val);
      if (node.left) queue.push(node.left);
      if (node.right) queue.push(node.right);
    }
    result.push(level);
  }
  return result;
}
```

### Max Depth
**O(n)** — Height of binary tree

```typescript
function maxDepth(root: TreeNode | null): number {
  if (!root) return 0;
  return 1 + Math.max(maxDepth(root.left), maxDepth(root.right));
}
```

### Validate BST
**O(n)** — Check if valid binary search tree using range constraints

```typescript
function isValidBST(root: TreeNode | null, min = -Infinity, max = Infinity): boolean {
  if (!root) return true;
  
  // Current value must be within valid range
  if (root.val <= min || root.val >= max) return false;
  
  // Left subtree: all values < current, Right: all values > current
  return isValidBST(root.left, min, root.val) && 
         isValidBST(root.right, root.val, max);
}
```

### Lowest Common Ancestor
**O(n)** — Find LCA of two nodes in binary tree

```typescript
function lowestCommonAncestor(
  root: TreeNode | null, p: TreeNode, q: TreeNode
): TreeNode | null {
  if (!root || root === p || root === q) return root;
  
  const left = lowestCommonAncestor(root.left, p, q);
  const right = lowestCommonAncestor(root.right, p, q);
  
  // If both sides return non-null, current node is LCA
  if (left && right) return root;
  return left || right;  // Return whichever found something
}
```

### Serialize/Deserialize Binary Tree
**O(n)** — Convert tree to string and back using BFS

```typescript
function serialize(root: TreeNode | null): string {
  if (!root) return '[]';
  const result: (number | null)[] = [], queue: (TreeNode | null)[] = [root];
  
  while (queue.length) {
    const node = queue.shift();
    if (node) {
      result.push(node.val);
      queue.push(node.left, node.right);
    } else {
      result.push(null);
    }
  }
  // Remove trailing nulls
  while (result[result.length - 1] === null) result.pop();
  return JSON.stringify(result);
}

function deserialize(data: string): TreeNode | null {
  const arr = JSON.parse(data);
  if (!arr.length) return null;
  
  const root = new TreeNode(arr[0]);
  const queue: TreeNode[] = [root];
  let i = 1;
  
  while (queue.length && i < arr.length) {
    const node = queue.shift()!;
    if (arr[i] !== null) {
      node.left = new TreeNode(arr[i]);
      queue.push(node.left);
    }
    i++;
    if (i < arr.length && arr[i] !== null) {
      node.right = new TreeNode(arr[i]);
      queue.push(node.right);
    }
    i++;
  }
  return root;
}
```

---

## 7. Graphs

### BFS (Shortest Path Unweighted)
**O(V+E)** — Level-by-level traversal, finds shortest path in unweighted graphs

```typescript
function bfs(graph: Map<number, number[]>, start: number): number[] {
  const visited = new Set<number>([start]);
  const queue = [start], result: number[] = [];
  
  while (queue.length) {
    const node = queue.shift()!;
    result.push(node);
    
    for (const neighbor of graph.get(node) || []) {
      if (!visited.has(neighbor)) {
        visited.add(neighbor);  // Mark visited when adding to queue
        queue.push(neighbor);
      }
    }
  }
  return result;
}
```

### DFS (Recursive)
**O(V+E)** — Explore as deep as possible before backtracking

```typescript
function dfs(
  graph: Map<number, number[]>, 
  start: number, 
  visited = new Set<number>()
): number[] {
  visited.add(start);
  const result = [start];
  
  for (const neighbor of graph.get(start) || []) {
    if (!visited.has(neighbor)) {
      result.push(...dfs(graph, neighbor, visited));
    }
  }
  return result;
}
```

### DFS (Iterative)
**O(V+E)** — Using explicit stack

```typescript
function dfsIterative(graph: Map<number, number[]>, start: number): number[] {
  const visited = new Set<number>();
  const stack = [start], result: number[] = [];
  
  while (stack.length) {
    const node = stack.pop()!;
    if (visited.has(node)) continue;
    
    visited.add(node);
    result.push(node);
    
    // Add neighbors in reverse for left-to-right order
    const neighbors = graph.get(node) || [];
    for (let i = neighbors.length - 1; i >= 0; i--) {
      if (!visited.has(neighbors[i])) stack.push(neighbors[i]);
    }
  }
  return result;
}
```

### Dijkstra's Algorithm
**O((V+E) log V)** — Shortest path in weighted graph with non-negative weights

```typescript
function dijkstra(
  graph: Map<number, [number, number][]>,  // node -> [neighbor, weight][]
  start: number
): Map<number, number> {
  const dist = new Map<number, number>();
  const pq: [number, number][] = [[0, start]];  // [distance, node]
  
  // Initialize all distances to infinity
  for (const node of graph.keys()) dist.set(node, Infinity);
  dist.set(start, 0);
  
  while (pq.length) {
    // Extract minimum (simple version - use proper heap for efficiency)
    pq.sort((a, b) => a[0] - b[0]);
    const [d, u] = pq.shift()!;
    
    if (d > dist.get(u)!) continue;  // Skip outdated entries
    
    for (const [v, weight] of graph.get(u) || []) {
      const newDist = d + weight;
      if (newDist < dist.get(v)!) {
        dist.set(v, newDist);
        pq.push([newDist, v]);
      }
    }
  }
  return dist;
}
```

### Bellman-Ford Algorithm
**O(V·E)** — Shortest path with negative weights, detects negative cycles

```typescript
function bellmanFord(
  edges: [number, number, number][],  // [from, to, weight]
  n: number,
  start: number
): number[] | null {
  const dist = new Array(n).fill(Infinity);
  dist[start] = 0;
  
  // Relax all edges V-1 times
  for (let i = 0; i < n - 1; i++) {
    for (const [u, v, w] of edges) {
      if (dist[u] !== Infinity && dist[u] + w < dist[v]) {
        dist[v] = dist[u] + w;
      }
    }
  }
  
  // Check for negative cycles (one more iteration)
  for (const [u, v, w] of edges) {
    if (dist[u] !== Infinity && dist[u] + w < dist[v]) {
      return null;  // Negative cycle detected
    }
  }
  return dist;
}
```

### Detect Cycle (Directed Graph)
**O(V+E)** — Uses recursion stack to detect back edges

```typescript
function hasCycleDirected(graph: Map<number, number[]>): boolean {
  const visited = new Set<number>();
  const recStack = new Set<number>();  // Current recursion path
  
  function dfs(node: number): boolean {
    visited.add(node);
    recStack.add(node);
    
    for (const neighbor of graph.get(node) || []) {
      if (!visited.has(neighbor) && dfs(neighbor)) return true;
      if (recStack.has(neighbor)) return true;  // Back edge = cycle
    }
    
    recStack.delete(node);  // Backtrack
    return false;
  }
  
  for (const node of graph.keys()) {
    if (!visited.has(node) && dfs(node)) return true;
  }
  return false;
}
```

### Topological Sort (Kahn's Algorithm)
**O(V+E)** — For DAGs, returns ordering where all edges point forward

```typescript
function topologicalSort(
  graph: Map<number, number[]>, 
  numNodes: number
): number[] {
  // Calculate in-degree for each node
  const inDegree = new Array(numNodes).fill(0);
  for (const neighbors of graph.values()) {
    for (const n of neighbors) inDegree[n]++;
  }
  
  // Start with nodes having no incoming edges
  const queue = inDegree
    .map((d, i) => d === 0 ? i : -1)
    .filter(i => i >= 0);
  const result: number[] = [];
  
  while (queue.length) {
    const node = queue.shift()!;
    result.push(node);
    
    for (const neighbor of graph.get(node) || []) {
      if (--inDegree[neighbor] === 0) queue.push(neighbor);
    }
  }
  
  return result.length === numNodes ? result : [];  // Empty if cycle exists
}
```

### Number of Islands
**O(m·n)** — Count connected components in 2D grid using DFS/BFS

```typescript
function numIslands(grid: string[][]): number {
  if (!grid.length) return 0;
  const m = grid.length, n = grid[0].length;
  let count = 0;
  
  const dfs = (i: number, j: number) => {
    // Boundary check and water check
    if (i < 0 || i >= m || j < 0 || j >= n || grid[i][j] === '0') return;
    
    grid[i][j] = '0';  // Mark as visited
    dfs(i + 1, j);     // Explore all 4 directions
    dfs(i - 1, j);
    dfs(i, j + 1);
    dfs(i, j - 1);
  };
  
  for (let i = 0; i < m; i++) {
    for (let j = 0; j < n; j++) {
      if (grid[i][j] === '1') {
        count++;
        dfs(i, j);
      }
    }
  }
  return count;
}
```

---

## 8. Dynamic Programming

### Fibonacci
**O(n) time, O(1) space** — Bottom-up with space optimization

```typescript
function fib(n: number): number {
  if (n <= 1) return n;
  
  let prev = 0, curr = 1;
  for (let i = 2; i <= n; i++) {
    [prev, curr] = [curr, prev + curr];  // Rolling array
  }
  return curr;
}
```

### Climbing Stairs
**O(n)** — Ways to climb n stairs taking 1 or 2 steps at a time

```typescript
function climbStairs(n: number): number {
  if (n <= 2) return n;
  
  let prev = 1, curr = 2;  // dp[1] = 1, dp[2] = 2
  for (let i = 3; i <= n; i++) {
    [prev, curr] = [curr, prev + curr];  // dp[i] = dp[i-1] + dp[i-2]
  }
  return curr;
}
```

### Maximum Subarray (Kadane's)
**O(n)** — Find contiguous subarray with largest sum

```typescript
function maxSubArray(nums: number[]): number {
  let maxSum = nums[0], currSum = nums[0];
  
  for (let i = 1; i < nums.length; i++) {
    // Either extend current subarray or start new one
    currSum = Math.max(nums[i], currSum + nums[i]);
    maxSum = Math.max(maxSum, currSum);
  }
  return maxSum;
}
```

### Coin Change
**O(amount × coins)** — Minimum coins needed to make amount

```typescript
function coinChange(coins: number[], amount: number): number {
  // dp[i] = min coins to make amount i
  const dp = new Array(amount + 1).fill(Infinity);
  dp[0] = 0;  // Base case: 0 coins for amount 0
  
  for (let i = 1; i <= amount; i++) {
    for (const coin of coins) {
      if (coin <= i) {
        dp[i] = Math.min(dp[i], dp[i - coin] + 1);
      }
    }
  }
  return dp[amount] === Infinity ? -1 : dp[amount];
}
```

### Longest Increasing Subsequence
**O(n log n)** — Binary search approach for optimal performance

```typescript
function lengthOfLIS(nums: number[]): number {
  const tails: number[] = [];  // tails[i] = smallest tail for LIS of length i+1
  
  for (const num of nums) {
    // Binary search for position
    let lo = 0, hi = tails.length;
    while (lo < hi) {
      const mid = Math.floor((lo + hi) / 2);
      tails[mid] < num ? lo = mid + 1 : hi = mid;
    }
    
    if (lo === tails.length) tails.push(num);  // Extend LIS
    else tails[lo] = num;  // Replace to keep smallest tail
  }
  return tails.length;
}
```

### Longest Common Subsequence
**O(m×n)** — Classic 2D DP problem

```typescript
function longestCommonSubsequence(s1: string, s2: string): number {
  const m = s1.length, n = s2.length;
  // dp[i][j] = LCS length of s1[0..i-1] and s2[0..j-1]
  const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      if (s1[i - 1] === s2[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1] + 1;  // Characters match
      } else {
        dp[i][j] = Math.max(dp[i - 1][j], dp[i][j - 1]);  // Take best
      }
    }
  }
  return dp[m][n];
}
```

### 0/1 Knapsack
**O(n×W)** — Maximum value within weight capacity, space optimized

```typescript
function knapsack(
  weights: number[], 
  values: number[], 
  capacity: number
): number {
  const n = weights.length;
  const dp = new Array(capacity + 1).fill(0);
  
  for (let i = 0; i < n; i++) {
    // Traverse backwards to avoid using same item twice
    for (let w = capacity; w >= weights[i]; w--) {
      dp[w] = Math.max(dp[w], dp[w - weights[i]] + values[i]);
    }
  }
  return dp[capacity];
}
```

### Edit Distance
**O(m×n)** — Minimum operations to convert s1 to s2 (insert, delete, replace)

```typescript
function minDistance(s1: string, s2: string): number {
  const m = s1.length, n = s2.length;
  const dp = Array.from({ length: m + 1 }, (_, i) => 
    Array.from({ length: n + 1 }, (_, j) => i === 0 ? j : j === 0 ? i : 0)
  );
  
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      if (s1[i - 1] === s2[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1];  // No operation needed
      } else {
        dp[i][j] = 1 + Math.min(
          dp[i - 1][j],      // Delete
          dp[i][j - 1],      // Insert
          dp[i - 1][j - 1]   // Replace
        );
      }
    }
  }
  return dp[m][n];
}
```

### House Robber
**O(n)** — Max money without robbing adjacent houses

```typescript
function rob(nums: number[]): number {
  if (nums.length === 0) return 0;
  if (nums.length === 1) return nums[0];
  
  let prev2 = 0, prev1 = 0;  // dp[i-2], dp[i-1]
  
  for (const num of nums) {
    const curr = Math.max(prev1, prev2 + num);
    prev2 = prev1;
    prev1 = curr;
  }
  return prev1;
}
```

---

## 9. Backtracking

### Subsets
**O(n·2^n)** — Generate all possible subsets

```typescript
function subsets(nums: number[]): number[][] {
  const result: number[][] = [];
  
  function backtrack(start: number, current: number[]) {
    result.push([...current]);  // Add current subset
    
    for (let i = start; i < nums.length; i++) {
      current.push(nums[i]);        // Include element
      backtrack(i + 1, current);    // Recurse with remaining elements
      current.pop();                // Backtrack (exclude element)
    }
  }
  
  backtrack(0, []);
  return result;
}
```

### Permutations
**O(n·n!)** — Generate all permutations

```typescript
function permute(nums: number[]): number[][] {
  const result: number[][] = [];
  
  function backtrack(current: number[], remaining: number[]) {
    if (remaining.length === 0) {
      result.push([...current]);
      return;
    }
    
    for (let i = 0; i < remaining.length; i++) {
      current.push(remaining[i]);
      // Create new remaining array without current element
      backtrack(current, [...remaining.slice(0, i), ...remaining.slice(i + 1)]);
      current.pop();
    }
  }
  
  backtrack([], nums);
  return result;
}
```

### Combination Sum
**O(2^target)** — Find all combinations that sum to target (can reuse elements)

```typescript
function combinationSum(candidates: number[], target: number): number[][] {
  const result: number[][] = [];
  
  function backtrack(start: number, current: number[], remaining: number) {
    if (remaining === 0) {
      result.push([...current]);
      return;
    }
    if (remaining < 0) return;
    
    for (let i = start; i < candidates.length; i++) {
      current.push(candidates[i]);
      backtrack(i, current, remaining - candidates[i]);  // i, not i+1 (reuse allowed)
      current.pop();
    }
  }
  
  backtrack(0, [], target);
  return result;
}
```

### N-Queens
**O(n!)** — Place n queens on n×n board with no attacks

```typescript
function solveNQueens(n: number): string[][] {
  const result: string[][] = [];
  const board = Array.from({ length: n }, () => '.'.repeat(n));
  const cols = new Set<number>();      // Occupied columns
  const diag1 = new Set<number>();     // row - col diagonals
  const diag2 = new Set<number>();     // row + col diagonals
  
  function backtrack(row: number) {
    if (row === n) {
      result.push([...board]);
      return;
    }
    
    for (let col = 0; col < n; col++) {
      if (cols.has(col) || diag1.has(row - col) || diag2.has(row + col)) continue;
      
      // Place queen
      cols.add(col); diag1.add(row - col); diag2.add(row + col);
      board[row] = board[row].substring(0, col) + 'Q' + board[row].substring(col + 1);
      
      backtrack(row + 1);
      
      // Remove queen (backtrack)
      cols.delete(col); diag1.delete(row - col); diag2.delete(row + col);
      board[row] = board[row].substring(0, col) + '.' + board[row].substring(col + 1);
    }
  }
  
  backtrack(0);
  return result;
}
```

### Word Search
**O(m·n·4^L)** — Find if word exists in grid following adjacent cells

```typescript
function exist(board: string[][], word: string): boolean {
  const m = board.length, n = board[0].length;
  
  function dfs(i: number, j: number, k: number): boolean {
    if (k === word.length) return true;  // Found complete word
    if (i < 0 || i >= m || j < 0 || j >= n) return false;
    if (board[i][j] !== word[k]) return false;
    
    const temp = board[i][j];
    board[i][j] = '#';  // Mark visited
    
    const found = dfs(i + 1, j, k + 1) || dfs(i - 1, j, k + 1) ||
                  dfs(i, j + 1, k + 1) || dfs(i, j - 1, k + 1);
    
    board[i][j] = temp;  // Restore (backtrack)
    return found;
  }
  
  for (let i = 0; i < m; i++) {
    for (let j = 0; j < n; j++) {
      if (dfs(i, j, 0)) return true;
    }
  }
  return false;
}
```

---

## 10. Data Structures

### Min Heap (Priority Queue)
**O(log n) push/pop** — Array-based implementation with swim-up and sink-down

```typescript
class MinHeap {
  private heap: number[] = [];
  
  push(val: number) {
    this.heap.push(val);
    this.bubbleUp(this.heap.length - 1);
  }
  
  pop(): number | undefined {
    if (!this.heap.length) return undefined;
    const min = this.heap[0];
    const last = this.heap.pop()!;
    
    if (this.heap.length) {
      this.heap[0] = last;
      this.bubbleDown(0);
    }
    return min;
  }
  
  private bubbleUp(i: number) {
    while (i > 0) {
      const parent = Math.floor((i - 1) / 2);
      if (this.heap[i] >= this.heap[parent]) break;
      [this.heap[i], this.heap[parent]] = [this.heap[parent], this.heap[i]];
      i = parent;
    }
  }
  
  private bubbleDown(i: number) {
    while (true) {
      const left = 2 * i + 1, right = 2 * i + 2;
      let smallest = i;
      
      if (left < this.heap.length && this.heap[left] < this.heap[smallest]) 
        smallest = left;
      if (right < this.heap.length && this.heap[right] < this.heap[smallest]) 
        smallest = right;
      if (smallest === i) break;
      
      [this.heap[i], this.heap[smallest]] = [this.heap[smallest], this.heap[i]];
      i = smallest;
    }
  }
  
  peek = () => this.heap[0];
  size = () => this.heap.length;
}
```

### Trie (Prefix Tree)
**O(m) operations** — For efficient string prefix search

```typescript
class TrieNode {
  children = new Map<string, TrieNode>();
  isEnd = false;
}

class Trie {
  root = new TrieNode();
  
  insert(word: string) {
    let node = this.root;
    for (const c of word) {
      if (!node.children.has(c)) {
        node.children.set(c, new TrieNode());
      }
      node = node.children.get(c)!;
    }
    node.isEnd = true;  // Mark end of word
  }
  
  search(word: string): boolean {
    const node = this.traverse(word);
    return node !== null && node.isEnd;
  }
  
  startsWith(prefix: string): boolean {
    return this.traverse(prefix) !== null;
  }
  
  private traverse(s: string): TrieNode | null {
    let node = this.root;
    for (const c of s) {
      if (!node.children.has(c)) return null;
      node = node.children.get(c)!;
    }
    return node;
  }
}
```

### Union-Find (Disjoint Set)
**~O(α(n)) ≈ O(1) amortized** — Path compression + union by rank

```typescript
class UnionFind {
  parent: number[];
  rank: number[];
  
  constructor(n: number) {
    this.parent = Array.from({ length: n }, (_, i) => i);  // Each node is its own parent
    this.rank = new Array(n).fill(0);
  }
  
  find(x: number): number {
    if (this.parent[x] !== x) {
      this.parent[x] = this.find(this.parent[x]);  // Path compression
    }
    return this.parent[x];
  }
  
  union(x: number, y: number): boolean {
    const px = this.find(x), py = this.find(y);
    if (px === py) return false;  // Already in same set
    
    // Union by rank: attach smaller tree under larger tree
    if (this.rank[px] < this.rank[py]) this.parent[px] = py;
    else if (this.rank[px] > this.rank[py]) this.parent[py] = px;
    else { this.parent[py] = px; this.rank[px]++; }
    
    return true;
  }
  
  connected(x: number, y: number): boolean {
    return this.find(x) === this.find(y);
  }
}
```

### LRU Cache
**O(1) get/put** — Using Map to maintain insertion order

```typescript
class LRUCache {
  private capacity: number;
  private cache = new Map<number, number>();
  
  constructor(capacity: number) {
    this.capacity = capacity;
  }
  
  get(key: number): number {
    if (!this.cache.has(key)) return -1;
    
    // Move to end (most recently used)
    const val = this.cache.get(key)!;
    this.cache.delete(key);
    this.cache.set(key, val);
    return val;
  }
  
  put(key: number, value: number) {
    if (this.cache.has(key)) {
      this.cache.delete(key);  // Remove to update position
    } else if (this.cache.size >= this.capacity) {
      // Remove least recently used (first item)
      const firstKey = this.cache.keys().next().value;
      this.cache.delete(firstKey);
    }
    this.cache.set(key, value);
  }
}
```

---

## 11. Stack & Queue Problems

### Valid Parentheses
**O(n)** — Check if brackets are properly matched

```typescript
function isValid(s: string): boolean {
  const stack: string[] = [];
  const pairs: Record<string, string> = { ')': '(', '}': '{', ']': '[' };
  
  for (const c of s) {
    if (c in pairs) {
      if (stack.pop() !== pairs[c]) return false;  // Mismatch
    } else {
      stack.push(c);  // Opening bracket
    }
  }
  return stack.length === 0;  // All brackets matched
}
```

### Min Stack
**O(1) all operations** — Stack that supports getMin in constant time

```typescript
class MinStack {
  private stack: number[] = [];
  private minStack: number[] = [];  // Track minimum at each level
  
  push(val: number) {
    this.stack.push(val);
    const min = this.minStack.length ? Math.min(val, this.getMin()) : val;
    this.minStack.push(min);
  }
  
  pop() {
    this.stack.pop();
    this.minStack.pop();
  }
  
  top(): number {
    return this.stack[this.stack.length - 1];
  }
  
  getMin(): number {
    return this.minStack[this.minStack.length - 1];
  }
}
```

### Daily Temperatures
**O(n)** — Monotonic decreasing stack to find next greater

```typescript
function dailyTemperatures(temperatures: number[]): number[] {
  const n = temperatures.length;
  const result = new Array(n).fill(0);
  const stack: number[] = [];  // Stack of indices
  
  for (let i = 0; i < n; i++) {
    // Pop all smaller temperatures
    while (stack.length && temperatures[i] > temperatures[stack[stack.length - 1]]) {
      const j = stack.pop()!;
      result[j] = i - j;  // Days until warmer temperature
    }
    stack.push(i);
  }
  return result;
}
```

### Largest Rectangle in Histogram
**O(n)** — Monotonic stack to find max rectangle area

```typescript
function largestRectangleArea(heights: number[]): number {
  const stack: number[] = [];  // Indices of increasing heights
  let maxArea = 0;
  
  for (let i = 0; i <= heights.length; i++) {
    const h = i === heights.length ? 0 : heights[i];
    
    while (stack.length && h < heights[stack[stack.length - 1]]) {
      const height = heights[stack.pop()!];
      const width = stack.length ? i - stack[stack.length - 1] - 1 : i;
      maxArea = Math.max(maxArea, height * width);
    }
    stack.push(i);
  }
  return maxArea;
}
```

---

## 12. Intervals

### Merge Intervals
**O(n log n)** — Merge overlapping intervals

```typescript
function merge(intervals: number[][]): number[][] {
  if (!intervals.length) return [];
  
  // Sort by start time
  intervals.sort((a, b) => a[0] - b[0]);
  const result = [intervals[0]];
  
  for (let i = 1; i < intervals.length; i++) {
    const last = result[result.length - 1];
    const curr = intervals[i];
    
    if (curr[0] <= last[1]) {
      // Overlapping: extend the end
      last[1] = Math.max(last[1], curr[1]);
    } else {
      // Non-overlapping: add new interval
      result.push(curr);
    }
  }
  return result;
}
```

### Insert Interval
**O(n)** — Insert new interval and merge if necessary

```typescript
function insert(intervals: number[][], newInterval: number[]): number[][] {
  const result: number[][] = [];
  let i = 0;
  
  // Add all intervals ending before newInterval starts
  while (i < intervals.length && intervals[i][1] < newInterval[0]) {
    result.push(intervals[i++]);
  }
  
  // Merge overlapping intervals
  while (i < intervals.length && intervals[i][0] <= newInterval[1]) {
    newInterval[0] = Math.min(newInterval[0], intervals[i][0]);
    newInterval[1] = Math.max(newInterval[1], intervals[i][1]);
    i++;
  }
  result.push(newInterval);
  
  // Add remaining intervals
  while (i < intervals.length) {
    result.push(intervals[i++]);
  }
  return result;
}
```

### Meeting Rooms II
**O(n log n)** — Minimum number of meeting rooms required

```typescript
function minMeetingRooms(intervals: number[][]): number {
  const starts = intervals.map(i => i[0]).sort((a, b) => a - b);
  const ends = intervals.map(i => i[1]).sort((a, b) => a - b);
  
  let rooms = 0, maxRooms = 0;
  let s = 0, e = 0;
  
  while (s < intervals.length) {
    if (starts[s] < ends[e]) {
      rooms++;  // New meeting starts before any ends
      s++;
    } else {
      rooms--;  // A meeting ended
      e++;
    }
    maxRooms = Math.max(maxRooms, rooms);
  }
  return maxRooms;
}
```

---

## 13. Bit Manipulation

### Common Operations

```typescript
// Check if bit at position i is set
const getBit = (n: number, i: number) => (n >> i) & 1;

// Set bit at position i
const setBit = (n: number, i: number) => n | (1 << i);

// Clear bit at position i
const clearBit = (n: number, i: number) => n & ~(1 << i);

// Toggle bit at position i
const toggleBit = (n: number, i: number) => n ^ (1 << i);

// Check if power of 2 (only one bit set)
const isPowerOfTwo = (n: number) => n > 0 && (n & (n - 1)) === 0;

// Count set bits (Brian Kernighan's algorithm)
function countBits(n: number): number {
  let count = 0;
  while (n) {
    n &= n - 1;  // Clear lowest set bit
    count++;
  }
  return count;
}

// Get lowest set bit
const lowestSetBit = (n: number) => n & -n;

// Check if number has alternating bits
const hasAlternatingBits = (n: number) => {
  const xor = n ^ (n >> 1);  // Should be all 1s
  return (xor & (xor + 1)) === 0;
};
```

### Single Number
**O(n)** — Find element appearing once (others appear twice)

```typescript
function singleNumber(nums: number[]): number {
  // XOR: a ^ a = 0, a ^ 0 = a
  // All pairs cancel out, leaving the single number
  return nums.reduce((acc, n) => acc ^ n, 0);
}
```

### Missing Number
**O(n)** — Find missing number in range [0, n]

```typescript
function missingNumber(nums: number[]): number {
  const n = nums.length;
  // XOR all indices with all numbers
  // Pairs cancel, leaving missing number
  let xor = n;  // Include n in the XOR
  for (let i = 0; i < n; i++) {
    xor ^= i ^ nums[i];
  }
  return xor;
}
```

---

## 14. Matrix Operations

### Rotate Matrix 90° Clockwise
**O(n²)** — In-place rotation: transpose then reverse rows

```typescript
function rotate(matrix: number[][]): void {
  const n = matrix.length;
  
  // Transpose: swap matrix[i][j] with matrix[j][i]
  for (let i = 0; i < n; i++) {
    for (let j = i + 1; j < n; j++) {
      [matrix[i][j], matrix[j][i]] = [matrix[j][i], matrix[i][j]];
    }
  }
  
  // Reverse each row
  for (let i = 0; i < n; i++) {
    matrix[i].reverse();
  }
}
```

### Spiral Order
**O(m×n)** — Traverse matrix in spiral order

```typescript
function spiralOrder(matrix: number[][]): number[] {
  if (!matrix.length) return [];
  const result: number[] = [];
  
  let top = 0, bottom = matrix.length - 1;
  let left = 0, right = matrix[0].length - 1;
  
  while (top <= bottom && left <= right) {
    // Right
    for (let j = left; j <= right; j++) result.push(matrix[top][j]);
    top++;
    
    // Down
    for (let i = top; i <= bottom; i++) result.push(matrix[i][right]);
    right--;
    
    // Left (if rows remain)
    if (top <= bottom) {
      for (let j = right; j >= left; j--) result.push(matrix[bottom][j]);
      bottom--;
    }
    
    // Up (if columns remain)
    if (left <= right) {
      for (let i = bottom; i >= top; i--) result.push(matrix[i][left]);
      left++;
    }
  }
  return result;
}
```

### Set Matrix Zeroes
**O(m×n) time, O(1) space** — Set entire row and column to 0 if element is 0

```typescript
function setZeroes(matrix: number[][]): void {
  const m = matrix.length, n = matrix[0].length;
  let firstRowZero = false, firstColZero = false;
  
  // Check if first row/col should be zero
  for (let j = 0; j < n; j++) if (matrix[0][j] === 0) firstRowZero = true;
  for (let i = 0; i < m; i++) if (matrix[i][0] === 0) firstColZero = true;
  
  // Use first row/col as markers
  for (let i = 1; i < m; i++) {
    for (let j = 1; j < n; j++) {
      if (matrix[i][j] === 0) {
        matrix[i][0] = 0;
        matrix[0][j] = 0;
      }
    }
  }
  
  // Zero out cells based on markers
  for (let i = 1; i < m; i++) {
    for (let j = 1; j < n; j++) {
      if (matrix[i][0] === 0 || matrix[0][j] === 0) matrix[i][j] = 0;
    }
  }
  
  // Handle first row/col
  if (firstRowZero) for (let j = 0; j < n; j++) matrix[0][j] = 0;
  if (firstColZero) for (let i = 0; i < m; i++) matrix[i][0] = 0;
}
```

---

## 15. Common Utilities

### Array Helpers

```typescript
// Swap elements
const swap = <T>(arr: T[], i: number, j: number) => 
  [arr[i], arr[j]] = [arr[j], arr[i]];

// Fisher-Yates shuffle (in-place, uniform distribution)
function shuffle<T>(arr: T[]): T[] {
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

// Generate range [start, end)
const range = (start: number, end: number) => 
  Array.from({ length: end - start }, (_, i) => start + i);

// Chunk array into groups of size n
const chunk = <T>(arr: T[], n: number): T[][] =>
  Array.from({ length: Math.ceil(arr.length / n) }, (_, i) =>
    arr.slice(i * n, i * n + n));
```

### Math Utilities

```typescript
// GCD (Euclidean algorithm)
const gcd = (a: number, b: number): number => b === 0 ? a : gcd(b, a % b);

// LCM using GCD
const lcm = (a: number, b: number): number => (a * b) / gcd(a, b);

// Check if prime
const isPrime = (n: number): boolean => {
  if (n < 2) return false;
  for (let i = 2; i * i <= n; i++) {
    if (n % i === 0) return false;
  }
  return true;
};

// Modular exponentiation: (base^exp) % mod
const modPow = (base: number, exp: number, mod: number): number => {
  let result = 1;
  base %= mod;
  while (exp > 0) {
    if (exp % 2 === 1) result = (result * base) % mod;
    exp = Math.floor(exp / 2);
    base = (base * base) % mod;
  }
  return result;
};

// Sieve of Eratosthenes: all primes up to n
function sieve(n: number): number[] {
  const isPrime = new Array(n + 1).fill(true);
  isPrime[0] = isPrime[1] = false;
  
  for (let i = 2; i * i <= n; i++) {
    if (isPrime[i]) {
      for (let j = i * i; j <= n; j += i) isPrime[j] = false;
    }
  }
  return isPrime.map((p, i) => p ? i : -1).filter(i => i > 0);
}
```

### String Utilities

```typescript
// Reverse string
const reverseString = (s: string): string => s.split('').reverse().join('');

// Check anagram
const isAnagram = (s1: string, s2: string): boolean => {
  if (s1.length !== s2.length) return false;
  const count = new Map<string, number>();
  
  for (const c of s1) count.set(c, (count.get(c) || 0) + 1);
  for (const c of s2) {
    if (!count.get(c)) return false;
    count.set(c, count.get(c)! - 1);
  }
  return true;
};

// Character frequency map
const charFreq = (s: string): Map<string, number> => {
  const freq = new Map<string, number>();
  for (const c of s) freq.set(c, (freq.get(c) || 0) + 1);
  return freq;
};

// KMP pattern matching preprocessing
function computeLPS(pattern: string): number[] {
  const lps = new Array(pattern.length).fill(0);
  let len = 0, i = 1;
  
  while (i < pattern.length) {
    if (pattern[i] === pattern[len]) {
      lps[i++] = ++len;
    } else if (len > 0) {
      len = lps[len - 1];
    } else {
      lps[i++] = 0;
    }
  }
  return lps;
}
```

---

## 16. TypeScript / JavaScript Quick Reference

### Type Annotations

```typescript
// Primitives
let num: number = 42;
let str: string = "hello";
let bool: boolean = true;
let nul: null = null;
let undef: undefined = undefined;

// Arrays
let arr: number[] = [1, 2, 3];
let arr2: Array<string> = ["a", "b"];

// Tuples
let tuple: [number, string] = [1, "hello"];

// Objects
let obj: { name: string; age: number } = { name: "John", age: 30 };

// Union types
let union: string | number = "hello";

// Type aliases
type Point = { x: number; y: number };

// Interfaces
interface Person { name: string; age?: number; }  // ? = optional

// Generics
function identity<T>(arg: T): T { return arg; }

// Function types
type MathOp = (a: number, b: number) => number;
const add: MathOp = (a, b) => a + b;
```

### Array Methods

```typescript
const arr = [1, 2, 3, 4, 5];

// Transformation
arr.map(x => x * 2);           // [2, 4, 6, 8, 10]
arr.filter(x => x > 2);        // [3, 4, 5]
arr.reduce((sum, x) => sum + x, 0);  // 15

// Searching
arr.find(x => x > 2);          // 3 (first match)
arr.findIndex(x => x > 2);     // 2 (index of first match)
arr.indexOf(3);                // 2 (index of value)
arr.includes(3);               // true
arr.some(x => x > 4);          // true (any match?)
arr.every(x => x > 0);         // true (all match?)

// Modification (mutates!)
arr.push(6);                   // Add to end, returns new length
arr.pop();                     // Remove from end, returns element
arr.unshift(0);                // Add to start, returns new length
arr.shift();                   // Remove from start, returns element
arr.splice(1, 2);              // Remove 2 elements at index 1
arr.splice(1, 0, 99);          // Insert 99 at index 1
arr.reverse();                 // Reverse in place
arr.sort((a, b) => a - b);     // Sort ascending (mutates!)

// Non-mutating
arr.slice(1, 3);               // [2, 3] (indices 1 to 2)
arr.concat([6, 7]);            // [1, 2, 3, 4, 5, 6, 7]
[...arr, 6];                   // Spread: same as concat
arr.join(', ');                // "1, 2, 3, 4, 5"
arr.flat();                    // Flatten nested arrays
arr.flatMap(x => [x, x*2]);    // Map then flatten
```

### String Methods

```typescript
const str = "Hello, World!";

// Access
str.charAt(0);                 // "H"
str[0];                        // "H"
str.charCodeAt(0);             // 72 (ASCII code)

// Search
str.indexOf("o");              // 4 (first occurrence)
str.lastIndexOf("o");          // 8 (last occurrence)
str.includes("World");         // true
str.startsWith("Hello");       // true
str.endsWith("!");             // true
str.search(/World/);           // 7 (regex search)

// Transform
str.toLowerCase();             // "hello, world!"
str.toUpperCase();             // "HELLO, WORLD!"
str.trim();                    // Remove whitespace from both ends
str.trimStart();               // Remove from start only
str.trimEnd();                 // Remove from end only
str.repeat(2);                 // "Hello, World!Hello, World!"
str.padStart(20, "*");         // "*******Hello, World!"
str.padEnd(20, "*");           // "Hello, World!*******"

// Extract/Replace
str.slice(0, 5);               // "Hello" (start, end)
str.substring(0, 5);           // "Hello" (same, but no negatives)
str.replace("World", "JS");    // "Hello, JS!" (first only)
str.replaceAll("l", "L");      // "HeLLo, WorLd!"
str.split(", ");               // ["Hello", "World!"]

// String.fromCharCode(65);    // "A" (from ASCII)
```

### Map and Set

```typescript
// Map: key-value pairs (any key type)
const map = new Map<string, number>();
map.set("a", 1);               // Add/update
map.get("a");                  // 1
map.has("a");                  // true
map.delete("a");               // Remove, returns boolean
map.clear();                   // Remove all
map.size;                      // Number of entries

// Map iteration
map.keys();                    // Iterator of keys
map.values();                  // Iterator of values
map.entries();                 // Iterator of [key, value]
map.forEach((val, key) => {}); // Iterate with callback

// Initialize from array
const map2 = new Map([["a", 1], ["b", 2]]);

// Set: unique values
const set = new Set<number>();
set.add(1);                    // Add value
set.has(1);                    // true
set.delete(1);                 // Remove, returns boolean
set.clear();                   // Remove all
set.size;                      // Number of elements

// Set from array (dedupe)
const unique = [...new Set([1, 2, 2, 3])];  // [1, 2, 3]

// Set operations (manual)
const a = new Set([1, 2, 3]);
const b = new Set([2, 3, 4]);
const union = new Set([...a, ...b]);                    // {1,2,3,4}
const intersection = new Set([...a].filter(x => b.has(x)));  // {2,3}
const difference = new Set([...a].filter(x => !b.has(x)));   // {1}
```

### Object Operations

```typescript
const obj = { a: 1, b: 2, c: 3 };

// Access/Check
Object.keys(obj);              // ["a", "b", "c"]
Object.values(obj);            // [1, 2, 3]
Object.entries(obj);           // [["a", 1], ["b", 2], ["c", 3]]
"a" in obj;                    // true
obj.hasOwnProperty("a");       // true

// Create/Copy
Object.assign({}, obj, {d: 4}); // Shallow copy + extend
{...obj, d: 4};                 // Spread: same as above
Object.fromEntries([["a", 1]]); // { a: 1 }

// Destructuring
const { a, b } = obj;          // a = 1, b = 2
const { a: x } = obj;          // x = 1 (rename)
const { d = 4 } = obj;         // d = 4 (default value)

// Array destructuring
const [first, second, ...rest] = [1, 2, 3, 4];  // 1, 2, [3, 4]
const [, , third] = [1, 2, 3]; // Skip elements
```

### Control Flow & Operators

```typescript
// Ternary
const result = condition ? valueIfTrue : valueIfFalse;

// Nullish coalescing (??)
const val = null ?? "default";  // "default" (only null/undefined)
const val2 = 0 ?? "default";    // 0 (0 is not nullish)

// Logical OR (||)
const val3 = 0 || "default";    // "default" (0 is falsy)

// Optional chaining (?.)
const x = obj?.nested?.prop;    // undefined if any part is null/undefined
const y = arr?.[0];             // Safe array access
const z = func?.();             // Safe function call

// Non-null assertion (!)
const definitelyExists = maybeNull!;  // Trust me, it's not null

// Type assertions
const canvas = document.getElementById("c") as HTMLCanvasElement;
const canvas2 = <HTMLCanvasElement>document.getElementById("c");

// for...of (values)
for (const val of [1, 2, 3]) { }

// for...in (keys/indices)
for (const key in { a: 1 }) { }

// Short-circuit evaluation
condition && doSomething();     // Execute if true
condition || doDefault();       // Execute if false
```

### Useful Patterns

```typescript
// Array initialization
new Array(5).fill(0);          // [0, 0, 0, 0, 0]
Array.from({ length: 5 }, (_, i) => i);  // [0, 1, 2, 3, 4]
Array.from({ length: 5 }, () => []);     // 5 independent arrays

// 2D array initialization
Array.from({ length: 3 }, () => new Array(4).fill(0));

// Swap values
[a, b] = [b, a];

// Clone array
const clone = [...arr];
const clone2 = arr.slice();

// Clone object (shallow)
const objClone = { ...obj };

// Deep clone (simple objects)
const deepClone = JSON.parse(JSON.stringify(obj));

// Remove duplicates
const unique = [...new Set(arr)];

// Group by (using reduce)
const grouped = arr.reduce((acc, item) => {
  const key = item.category;
  (acc[key] ||= []).push(item);
  return acc;
}, {} as Record<string, typeof arr>);

// Default object values
const counts: Record<string, number> = {};
counts[key] = (counts[key] || 0) + 1;
// Or with Map:
map.set(key, (map.get(key) || 0) + 1);

// Type guard
function isString(x: unknown): x is string {
  return typeof x === 'string';
}

// Infinity for comparisons
let min = Infinity;
let max = -Infinity;
```

---

*Generated for coding interview preparation. Good luck!* 🚀

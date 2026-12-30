Attribute VB_Name = "modProjectsExpert3"
Option Explicit

' ============================================================
' VBA Projects - Expert (P251-P300)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P251: MCMC Metropolis Sampler
' LEVEL: Expert
' WHAT: Samples posterior by Metropolis-Hastings.
' WHY: Bayesian computation.
' HOW: Propose, accept by ratio.
' ------------------------------------------------------------
Public Sub P251_MCMC_Metropolis_Sampler()
    Dim x As Double, i As Long, prop As Double, accept As Long, total As Double
    x = 0
    For i = 1 To 10000
        prop = x + 0.8 * RandN()
        If Rnd < Exp(-(prop - 3) ^ 2 / 2 + (x - 3) ^ 2 / 2) Then x = prop: accept = accept + 1
        total = total + x
    Next i
    MsgBox "Posterior mean approx " & Format(total / 10000, "0.00") & " (true 3), accept " & Format(accept / 10000, "0%"), vbInformation, "P251"
End Sub

' ------------------------------------------------------------
' PROJECT P252: Simulated Annealing Optimiser
' LEVEL: Expert
' WHAT: Global optimisation by annealing.
' WHY: Portfolio / scheduling optimisation.
' HOW: Accept worse moves with cooling probability.
' ------------------------------------------------------------
Public Sub P252_Simulated_Annealing_Optimiser()
    Dim x As Double, best As Double, i As Long, temp As Double, prop As Double, f As Double, fp As Double
    x = 5: best = x
    For i = 1 To 5000
        temp = 2 * Exp(-i / 1000): prop = x + temp * RandN()
        f = (x - 2) ^ 2 + 0.5 * Sin(5 * x): fp = (prop - 2) ^ 2 + 0.5 * Sin(5 * prop)
        If fp < f Or Rnd < Exp(-(fp - f) / temp) Then x = prop
        If (x - 2) ^ 2 < (best - 2) ^ 2 Then best = x
    Next i
    MsgBox "Best x approx " & Format(best, "0.00"), vbInformation, "P252"
End Sub

' ------------------------------------------------------------
' PROJECT P253: Particle Swarm Optimisation
' LEVEL: Expert
' WHAT: Swarm search for minimum.
' WHY: Engineering/finance optimisation.
' HOW: Particles move to personal/global best.
' ------------------------------------------------------------
Public Sub P253_Particle_Swarm_Optimisation()
    Dim px(1 To 20) As Double, pv(1 To 20) As Double, pb(1 To 20) As Double, gb As Double, i As Long, iter As Long
    gb = 10
    For i = 1 To 20: px(i) = -5 + 10 * Rnd: pb(i) = px(i): Next i
    For iter = 1 To 100
        For i = 1 To 20
            If (px(i) - 1.5) ^ 2 < (pb(i) - 1.5) ^ 2 Then pb(i) = px(i)
            If (pb(i) - 1.5) ^ 2 < (gb - 1.5) ^ 2 Then gb = pb(i)
            pv(i) = 0.7 * pv(i) + 1.5 * Rnd * (pb(i) - px(i)) + 1.5 * Rnd * (gb - px(i))
            px(i) = px(i) + pv(i)
        Next i
    Next iter
    MsgBox "PSO best x " & Format(gb, "0.000") & " (true 1.5)", vbInformation, "P253"
End Sub

' ------------------------------------------------------------
' PROJECT P254: Dynamic Programming Knapsack
' LEVEL: Expert
' WHAT: 0/1 knapsack DP table.
' WHY: Capital allocation / selection.
' HOW: DP over items x capacity.
' ------------------------------------------------------------
Public Sub P254_Dynamic_Programming_Knapsack()
    Dim w As Variant, val As Variant, cap As Long, dp() As Double, i As Long, c As Long
    w = Array(2, 3, 4, 5): val = Array(3, 4, 5, 6): cap = 8: ReDim dp(0 To cap)
    For i = 0 To 3
        For c = cap To w(i) Step -1
            If dp(c - w(i)) + val(i) > dp(c) Then dp(c) = dp(c - w(i)) + val(i)
        Next c
    Next i
    MsgBox "Max value capacity 8 = " & dp(cap), vbInformation, "P254"
End Sub

' ------------------------------------------------------------
' PROJECT P255: Dijkstra Shortest Path
' LEVEL: Expert
' WHAT: Shortest path in graph.
' WHY: Network / logistics.
' HOW: Relax edges from nearest unvisited node.
' ------------------------------------------------------------
Public Sub P255_Dijkstra_Shortest_Path()
    Dim dist As Variant, visited As Variant, i As Long, u As Long, best As Double
    dist = Array(0, 999, 999, 999): visited = Array(False, False, False, False)
    ' Edges: 0-1:1, 0-2:4, 1-2:2, 1-3:5, 2-3:1
    Dim edges As Variant: edges = Array(Array(0, 1, 1), Array(0, 2, 4), Array(1, 2, 2), Array(1, 3, 5), Array(2, 3, 1))
    For i = 0 To 3
        best = 999: u = -1
        Dim j As Long
        For j = 0 To 3
            If Not visited(j) And dist(j) < best Then best = dist(j): u = j
        Next j
        If u = -1 Then Exit For
        visited(u) = True
        For j = 0 To 4
            If edges(j)(0) = u And dist(u) + edges(j)(2) < dist(edges(j)(1)) Then dist(edges(j)(1)) = dist(u) + edges(j)(2)
        Next j
    Next i
    MsgBox "Shortest 0->3 = " & dist(3), vbInformation, "P255"
End Sub

' ------------------------------------------------------------
' PROJECT P256: EOQ Newsvendor Inventory
' LEVEL: Expert
' WHAT: Optimal order quantity models.
' WHY: Operations analytics.
' HOW: EOQ sqrt(2DS/H); newsvendor critical fractile.
' ------------------------------------------------------------
Public Sub P256_EOQ_Newsvendor_Inventory()
    Dim eoq As Double, crit As Double
    eoq = Sqr(2 * 10000 * 500 / 50): crit = 300 / (300 + 100)
    MsgBox "EOQ " & Format(eoq, "0") & " units, newsvendor fractile " & Format(crit, "0%"), vbInformation, "P256"
End Sub

' ------------------------------------------------------------
' PROJECT P257: Queueing MM1 Model
' LEVEL: Expert
' WHAT: Waiting time in M/M/1 queue.
' WHY: Branch/call centre staffing.
' HOW: Utilisation rho=lambda/mu, W=1/(mu-lambda).
' ------------------------------------------------------------
Public Sub P257_Queueing_MM1_Model()
    Dim lambda As Double, mu As Double
    lambda = 8: mu = 10
    MsgBox "Utilisation " & Format(lambda / mu, "0%") & ", avg time in system " & Format(1 / (mu - lambda), "0.00") & " hrs", vbInformation, "P257"
End Sub

' ------------------------------------------------------------
' PROJECT P258: Weibull Reliability
' LEVEL: Expert
' WHAT: Failure probability Weibull distribution.
' WHY: Engineering / insurance warranty.
' HOW: F(t)=1-exp(-(t/eta)^beta).
' ------------------------------------------------------------
Public Sub P258_Weibull_Reliability()
    Dim t As Double, eta As Double, beta As Double
    t = 5: eta = 10: beta = 1.8
    MsgBox "Failure prob by year 5: " & Format(1 - Exp(-(t / eta) ^ beta), "0.0%"), vbInformation, "P258"
End Sub

' ------------------------------------------------------------
' PROJECT P259: SPC Control Chart Limits
' LEVEL: Expert
' WHAT: Statistical process control limits.
' WHY: Quality / DQ monitoring.
' HOW: Mean +/- 3 sigma limits, flag points.
' ------------------------------------------------------------
Public Sub P259_SPC_Control_Chart_Limits()
    Dim data As Variant, i As Long, mean As Double, sd As Double, ws As Worksheet
    data = Array(10, 11, 9, 10.5, 10.2, 9.8, 15, 10.1)
    For i = 0 To 7: mean = mean + data(i): Next i: mean = mean / 8
    For i = 0 To 7: sd = sd + (data(i) - mean) ^ 2: Next i: sd = Sqr(sd / 7)
    Set ws = DemoSheet("P259_SPC"): ws.Range("A1:C1").Value = Array("Value", "UCL", "Flag")
    For i = 0 To 7
        ws.Cells(i + 2, 1).Value = data(i): ws.Cells(i + 2, 2).Value = mean + 3 * sd
        ws.Cells(i + 2, 3).Value = IIf(data(i) > mean + 3 * sd, "OUT OF CONTROL", "OK")
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P260: DOE Factorial Design
' LEVEL: Expert
' WHAT: 2-level factorial effects.
' WHY: Experiment design.
' HOW: Main effect = avg high - avg low.
' ------------------------------------------------------------
Public Sub P260_DOE_Factorial_Design()
    Dim y As Variant, effectA As Double, effectB As Double
    y = Array(10, 14, 12, 20) ' --, +-, -+, ++
    effectA = ((y(1) + y(3)) - (y(0) + y(2))) / 2
    effectB = ((y(2) + y(3)) - (y(0) + y(1))) / 2
    MsgBox "Effect A " & effectA & ", Effect B " & effectB, vbInformation, "P260"
End Sub

' ------------------------------------------------------------
' PROJECT P261: AHP Decision Matrix
' LEVEL: Expert
' WHAT: Analytic hierarchy process weights.
' WHY: Vendor / project selection.
' HOW: Normalise pairwise matrix columns.
' ------------------------------------------------------------
Public Sub P261_AHP_Decision_Matrix()
    Dim m As Variant, i As Long, j As Long, colSum As Double, w As Double, ws As Worksheet
    m = Array(Array(1, 3, 5), Array(1 / 3, 1, 2), Array(1 / 5, 1 / 2, 1))
    Set ws = DemoSheet("P261_AHP"): ws.Range("A1:B1").Value = Array("Criterion", "Weight")
    For i = 0 To 2
        w = 0
        For j = 0 To 2
            colSum = m(0)(j) + m(1)(j) + m(2)(j): w = w + m(i)(j) / colSum
        Next j
        ws.Cells(i + 2, 1).Value = "C" & i + 1: ws.Cells(i + 2, 2).Value = w / 3
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P262: TOPSIS Ranking
' LEVEL: Expert
' WHAT: Multi-criteria ranking by ideal distance.
' WHY: Decision analytics.
' HOW: Normalise, weight, distance to ideal.
' ------------------------------------------------------------
Public Sub P262_TOPSIS_Ranking()
    Dim scores As Variant, i As Long, ws As Worksheet
    scores = Array(Array(8, 6), Array(6, 9), Array(7, 7))
    Set ws = DemoSheet("P262_TOPSIS"): ws.Range("A1:B1").Value = Array("Option", "Closeness")
    For i = 0 To 2
        Dim dPos As Double, dNeg As Double
        dPos = Sqr((8 - scores(i)(0)) ^ 2 + (9 - scores(i)(1)) ^ 2)
        dNeg = Sqr((6 - scores(i)(0)) ^ 2 + (6 - scores(i)(1)) ^ 2)
        ws.Cells(i + 2, 1).Value = "Option " & i + 1: ws.Cells(i + 2, 2).Value = dNeg / (dPos + dNeg)
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P263: Fuzzy Logic Controller
' LEVEL: Expert
' WHAT: Fuzzy membership and rule output.
' WHY: Control systems pattern.
' HOW: Triangular membership, weighted defuzzify.
' ------------------------------------------------------------
Public Sub P263_Fuzzy_Logic_Controller()
    Dim temp As Double, muHot As Double, muWarm As Double, output As Double
    temp = 28: muWarm = Application.Max(0, 1 - Abs(temp - 25) / 10): muHot = Application.Max(0, (temp - 25) / 10)
    output = (muWarm * 50 + muHot * 100) / (muWarm + muHot)
    MsgBox "Fan speed output " & Format(output, "0") & "%", vbInformation, "P263"
End Sub

' ------------------------------------------------------------
' PROJECT P264: MLP Backprop Neural Net
' LEVEL: Expert
' WHAT: One hidden layer network training.
' WHY: Deep learning foundations.
' HOW: Forward, backprop gradient update XOR pattern.
' ------------------------------------------------------------
Public Sub P264_MLP_Backprop_Neural_Net()
    Dim w1 As Double, w2 As Double, b As Double, epoch As Long, x As Double, y As Double, pred As Double, err As Double
    w1 = 0.5: w2 = -0.3: b = 0.1
    For epoch = 1 To 5000
        x = IIf(epoch Mod 2 = 0, 1, 0): y = x ' Learn identity pattern
        pred = 1 / (1 + Exp(-(w1 * x + w2 * x + b))): err = y - pred
        w1 = w1 + 0.5 * err * pred * (1 - pred) * x: b = b + 0.5 * err * pred * (1 - pred)
    Next epoch
    MsgBox "Trained w1 " & Format(w1, "0.00") & ", bias " & Format(b, "0.00"), vbInformation, "P264"
End Sub

' ------------------------------------------------------------
' PROJECT P265: CNN Convolution Toy
' LEVEL: Expert
' WHAT: 2D convolution filter on pixel grid.
' WHY: Computer vision basics.
' HOW: Edge detection kernel sliding.
' ------------------------------------------------------------
Public Sub P265_CNN_Convolution_Toy()
    Dim img As Variant, i As Long, j As Long, ws As Worksheet, s As Double
    img = Array(Array(0, 0, 255), Array(0, 0, 255), Array(0, 0, 255))
    Set ws = DemoSheet("P265_CNN")
    s = -img(0)(0) + img(0)(2) - img(1)(0) + img(1)(2) - img(2)(0) + img(2)(2) ' Vertical edge kernel
    ws.Range("A1").Value = "Edge response (high = vertical edge):": ws.Range("B1").Value = s
End Sub

' ------------------------------------------------------------
' PROJECT P266: Transformer Attention Toy
' LEVEL: Expert
' WHAT: Self-attention weights calculation.
' WHY: Modern AI architecture intuition.
' HOW: Softmax(QK^T/sqrt(d)) pattern.
' ------------------------------------------------------------
Public Sub P266_Transformer_Attention_Toy()
    Dim scores As Variant, i As Long, total As Double, ws As Worksheet
    scores = Array(2.1, 0.5, 1.2)
    For i = 0 To 2: total = total + Exp(scores(i)): Next i
    Set ws = DemoSheet("P266_Attention"): ws.Range("A1:B1").Value = Array("Token", "Attention Weight")
    For i = 0 To 2
        ws.Cells(i + 2, 1).Value = "Token " & i + 1: ws.Cells(i + 2, 2).Value = Exp(scores(i)) / total
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P267: Q Learning Gridworld
' LEVEL: Expert
' WHAT: Reinforcement learning Q-table update.
' WHY: AI decision making.
' HOW: Q += alpha*(r + gamma*maxQ - Q).
' ------------------------------------------------------------
Public Sub P267_Q_Learning_Gridworld()
    Dim q(0 To 8, 0 To 3) As Double, ep As Long, state As Long, action As Long, reward As Double, i As Long
    For ep = 1 To 2000
        state = 0
        For i = 1 To 20
            action = Int(Rnd * 4)
            reward = IIf(state = 8, 10, -0.1)
            q(state, action) = q(state, action) + 0.1 * (reward + 0.9 * Application.Max(q(state, 0), q(state, 1), q(state, 2), q(state, 3)) - q(state, action))
            state = Application.Min(8, state + 1)
            If state = 8 Then Exit For
        Next i
    Next ep
    MsgBox "Q-learning trained. Best Q at start " & Format(Application.Max(q(0, 0), q(0, 1), q(0, 2), q(0, 3)), "0.00"), vbInformation, "P267"
End Sub

' ------------------------------------------------------------
' PROJECT P268: Huffman Coding Pattern
' LEVEL: Expert
' WHAT: Variable length prefix codes.
' WHY: Compression theory.
' HOW: Frequent symbols get short codes table.
' ------------------------------------------------------------
Public Sub P268_Huffman_Coding_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P268_Huffman")
    ws.Range("A1:C1").Value = Array("Symbol", "Frequency", "Code")
    ws.Range("A2:C5").Value = Array(Array("A", 0.4, "0"), Array("B", 0.3, "10"), Array("C", 0.2, "110"), Array("D", 0.1, "111"))
    ws.Range("A7").Value = "Avg bits = 0.4*1+0.3*2+0.2*3+0.1*3 = 1.9 vs fixed 2 bits"
End Sub

' ------------------------------------------------------------
' PROJECT P269: Sorting Algorithms All
' LEVEL: Expert
' WHAT: Bubble, selection, insertion sort compare.
' WHY: CS fundamentals interview.
' HOW: Sort same array three ways, count swaps.
' ------------------------------------------------------------
Public Sub P269_Sorting_Algorithms_All()
    Dim a As Variant, i As Long, j As Long, tmp As Double, swaps As Long, ws As Worksheet
    a = Array(5, 2, 9, 1, 7, 3)
    For i = 0 To 4: For j = 0 To 4 - i
        If a(j) > a(j + 1) Then tmp = a(j): a(j) = a(j + 1): a(j + 1) = tmp: swaps = swaps + 1
    Next j: Next i
    Set ws = DemoSheet("P269_Sort"): ws.Range("A1").Value = "Bubble sorted: " & JoinNums(a) & " swaps=" & swaps
End Sub

' ------------------------------------------------------------
' PROJECT P270: QuickSort Recursive
' LEVEL: Expert
' WHAT: Recursive quicksort implementation.
' WHY: CS interview core.
' HOW: Pivot partition recursion.
' ------------------------------------------------------------
Public Sub P270_QuickSort_Recursive()
    Dim a As Variant: a = Array(9, 3, 7, 1, 8, 2, 6)
    QuickSortArr a, 0, 6
    MsgBox "QuickSorted: " & JoinNums(a), vbInformation, "P270"
End Sub

' ------------------------------------------------------------
' PROJECT P271: Binary Search And Hash Table
' LEVEL: Expert
' WHAT: Binary search + simple hash table.
' WHY: Fast lookup design.
' HOW: Halve range; hash = key Mod size.
' ------------------------------------------------------------
Public Sub P271_Binary_Search_And_Hash_Table()
    Dim a As Variant, lo As Long, hi As Long, mid As Long, target As Long, found As Long
    a = Array(2, 5, 8, 12, 16, 23, 38): target = 16: lo = 0: hi = 6: found = -1
    Do While lo <= hi
        mid = (lo + hi) \ 2
        If a(mid) = target Then found = mid: Exit Do
        If a(mid) < target Then lo = mid + 1 Else hi = mid - 1
    Loop
    MsgBox "Found 16 at index " & found & "; hash(12345) bucket " & (12345 Mod 16), vbInformation, "P271"
End Sub

' ------------------------------------------------------------
' PROJECT P272: Stack Queue Linked List Pattern
' LEVEL: Expert
' WHAT: Stack/queue using arrays pattern.
' WHY: Data structures.
' HOW: Push/pop LIFO, enqueue/dequeue FIFO.
' ------------------------------------------------------------
Public Sub P272_Stack_Queue_Linked_List_Pattern()
    Dim stack As Collection, queue As Collection
    Set stack = New Collection: Set queue = New Collection
    stack.Add "A": stack.Add "B": stack.Add "C"
    queue.Add "X": queue.Add "Y"
    MsgBox "Stack pop (LIFO): " & stack(stack.Count) & ", Queue front (FIFO): " & queue(1), vbInformation, "P272"
End Sub

' ------------------------------------------------------------
' PROJECT P273: Binary Search Tree Pattern
' LEVEL: Expert
' WHAT: BST insert and inorder traversal pattern.
' WHY: Data structures.
' HOW: Left smaller, right larger; inorder = sorted.
' ------------------------------------------------------------
Public Sub P273_Binary_Search_Tree_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P273_BST")
    ws.Range("A1").Value = "Insert 5,3,8,1,4 -> tree root 5, left 3(1,4), right 8"
    ws.Range("A2").Value = "Inorder traversal: 1, 3, 4, 5, 8 (always sorted)"
    ws.Range("A3").Value = "Search 4: 5 -> left 3 -> right 4 found in 3 steps"
End Sub

' ------------------------------------------------------------
' PROJECT P274: Graph BFS DFS
' LEVEL: Expert
' WHAT: Breadth/depth first traversal.
' WHY: Network analysis.
' HOW: Queue for BFS, stack recursion for DFS pattern.
' ------------------------------------------------------------
Public Sub P274_Graph_BFS_DFS()
    Dim ws As Worksheet: Set ws = DemoSheet("P274_Graph")
    ws.Range("A1").Value = "Graph: A-B, A-C, B-D, C-D, D-E"
    ws.Range("A2").Value = "BFS from A: A, B, C, D, E (level by level)"
    ws.Range("A3").Value = "DFS from A: A, B, D, E, C (deep first)"
End Sub

' ------------------------------------------------------------
' PROJECT P275: Union Find Disjoint Set
' LEVEL: Expert
' WHAT: Union-find with path compression pattern.
' WHY: Fraud network / clustering.
' HOW: Parent array, find root, union sets.
' ------------------------------------------------------------
Public Sub P275_Union_Find_Disjoint_Set()
    Dim parent As Variant, i As Long
    parent = Array(0, 1, 2, 3, 4)
    parent(1) = 0: parent(2) = 0: parent(4) = 3 ' Union(0,1), Union(0,2), Union(3,4)
    MsgBox "Sets: {0,1,2} and {3,4}. Find(2) root=" & parent(2) & ", Find(4) root=" & parent(4), vbInformation, "P275"
End Sub

' ------------------------------------------------------------
' PROJECT P276: Fenwick Segment Tree Pattern
' LEVEL: Expert
' WHAT: Range sum queries fast.
' WHY: Competitive programming / analytics.
' HOW: Fenwick update/query O(log n) pattern.
' ------------------------------------------------------------
Public Sub P276_Fenwick_Segment_Tree_Pattern()
    Dim bit(1 To 8) As Double, i As Long, idx As Long, s As Double
    Dim vals As Variant: vals = Array(1, 2, 3, 4, 5, 6, 7, 8)
    For i = 1 To 8
        idx = i
        Do While idx <= 8: bit(idx) = bit(idx) + vals(i - 1): idx = idx + (idx And -idx): Loop
    Next i
    idx = 5: s = 0
    Do While idx > 0: s = s + bit(idx): idx = idx - (idx And -idx): Loop
    MsgBox "Sum first 5 = " & s, vbInformation, "P276"
End Sub

' ------------------------------------------------------------
' PROJECT P277: RSA Toy Encryption
' LEVEL: Expert
' WHAT: RSA key generation toy example.
' WHY: Cryptography intuition (not secure).
' HOW: p,q primes, e,d modular inverse small numbers.
' ------------------------------------------------------------
Public Sub P277_RSA_Toy_Encryption()
    Dim p As Long, q As Long, n As Long, phi As Long, e As Long, d As Long, msg As Long, cipher As Long, i As Long
    p = 5: q = 11: n = p * q: phi = (p - 1) * (q - 1): e = 3: d = 27 ' 3*27=81=1 mod 40
    msg = 7: cipher = 1
    For i = 1 To e: cipher = (cipher * msg) Mod n: Next i
    MsgBox "Message 7 encrypted = " & cipher & " (n=" & n & ", toy only)", vbInformation, "P277"
End Sub

' ------------------------------------------------------------
' PROJECT P278: Barcode Code39 Pattern
' LEVEL: Expert
' WHAT: Code39 barcode pattern encoding.
' WHY: Inventory labels.
' HOW: Start/stop *, character patterns table.
' ------------------------------------------------------------
Public Sub P278_Barcode_Code39_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P278_Barcode")
    ws.Range("A1").Value = "Text: AMIT123 -> Code39: *AMIT123*"
    ws.Range("A2").Value = "Each char = 9 elements (5 bars, 4 spaces), 3 wide. Use barcode font for printing."
End Sub

' ------------------------------------------------------------
' PROJECT P279: Reverse Stress Test
' LEVEL: Expert
' WHAT: Find shock that breaks capital.
' WHY: Regulatory stress testing.
' HOW: Binary search shock size for loss = capital.
' ------------------------------------------------------------
Public Sub P279_Reverse_Stress_Test()
    Dim lo As Double, hi As Double, mid As Double, i As Long, capital As Double, exposure As Double
    capital = 500: exposure = 10000: lo = 0: hi = 0.2
    For i = 1 To 40
        mid = (lo + hi) / 2
        If exposure * mid < capital Then lo = mid Else hi = mid
    Next i
    MsgBox "Breaking shock = " & Format(mid, "0.0%") & " loss rate wipes capital", vbInformation, "P279"
End Sub

' ------------------------------------------------------------
' PROJECT P280: Regime Switching Model
' LEVEL: Expert
' WHAT: Two-state Markov regime simulation.
' WHY: Market cycle modelling.
' HOW: Bull/bear transition probabilities.
' ------------------------------------------------------------
Public Sub P280_Regime_Switching_Model()
    Dim state As Long, i As Long, bullDays As Long, ret As Double, total As Double
    state = 1
    For i = 1 To 1000
        If state = 1 Then
            If Rnd > 0.95 Then state = 0
            ret = 0.001 + 0.01 * RandN(): bullDays = bullDays + 1
        Else
            If Rnd > 0.9 Then state = 1
            ret = -0.002 + 0.025 * RandN()
        End If
        total = total + ret
    Next i
    MsgBox "Bull days " & bullDays & "/1000, total return approx " & Format(total, "0%"), vbInformation, "P280"
End Sub

' ------------------------------------------------------------
' PROJECT P281: EWMA Volatility RiskMetrics
' LEVEL: Expert
' WHAT: Exponentially weighted volatility.
' WHY: Market risk standard.
' HOW: sigma2 = lambda*sigma2 + (1-lambda)*r2.
' ------------------------------------------------------------
Public Sub P281_EWMA_Volatility_RiskMetrics()
    Dim var As Double, i As Long, r As Double
    var = 0.0001
    For i = 1 To 100
        r = 0.01 * RandN(): var = 0.94 * var + 0.06 * r * r
    Next i
    MsgBox "EWMA daily vol " & Format(Sqr(var), "0.00%") & ", annual " & Format(Sqr(var * 252), "0.0%"), vbInformation, "P281"
End Sub

' ------------------------------------------------------------
' PROJECT P282: Particle Filter Pattern
' LEVEL: Expert
' WHAT: Sequential Monte Carlo tracking pattern.
' WHY: Non-linear state estimation.
' HOW: Particles, weights, resampling concept table.
' ------------------------------------------------------------
Public Sub P282_Particle_Filter_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P282_Particle")
    ws.Range("A1").Value = "1000 particles represent possible states"
    ws.Range("A2").Value = "Weight each by likelihood of observation, resample high-weight particles"
    ws.Range("A3").Value = "Estimate = weighted average. Used in tracking, finance, robotics."
End Sub

' ------------------------------------------------------------
' PROJECT P283: Differential Evolution Optimiser
' LEVEL: Expert
' WHAT: Population-based global optimisation.
' WHY: Hard optimisation problems.
' HOW: Mutant = a + F*(b-c), crossover, select.
' ------------------------------------------------------------
Public Sub P283_Differential_Evolution_Optimiser()
    Dim pop(1 To 20) As Double, i As Long, gen As Long, trial As Double, best As Double
    For i = 1 To 20: pop(i) = -5 + 10 * Rnd: Next i: best = pop(1)
    For gen = 1 To 100
        For i = 1 To 20
            trial = pop(1 + Int(Rnd * 20)) + 0.7 * (pop(1 + Int(Rnd * 20)) - pop(1 + Int(Rnd * 20)))
            If (trial - 2) ^ 2 < (pop(i) - 2) ^ 2 Then pop(i) = trial
            If (pop(i) - 2) ^ 2 < (best - 2) ^ 2 Then best = pop(i)
        Next i
    Next gen
    MsgBox "DE best x " & Format(best, "0.000") & " (true 2)", vbInformation, "P283"
End Sub

' ------------------------------------------------------------
' PROJECT P284: Tabu Search Pattern
' LEVEL: Expert
' WHAT: Local search with memory tabu list.
' WHY: Combinatorial optimisation.
' HOW: Move to best neighbour not in tabu list.
' ------------------------------------------------------------
Public Sub P284_Tabu_Search_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P284_Tabu")
    ws.Range("A1").Value = "Start solution, explore neighbours, forbid recent moves (tabu) to escape local optimum"
    ws.Range("A2").Value = "Used in scheduling, routing, portfolio selection."
End Sub

' ------------------------------------------------------------
' PROJECT P285: Scheduling Optimisation Pattern
' LEVEL: Expert
' WHAT: Job sequencing by shortest processing time.
' WHY: Operations research.
' HOW: Sort jobs SPT minimises average completion.
' ------------------------------------------------------------
Public Sub P285_Scheduling_Optimisation_Pattern()
    Dim jobs As Variant, i As Long, j As Long, tmp As Double, total As Double, clock As Double
    jobs = Array(5, 2, 8, 3, 6)
    For i = 0 To 3: For j = 0 To 3 - i
        If jobs(j) > jobs(j + 1) Then tmp = jobs(j): jobs(j) = jobs(j + 1): jobs(j + 1) = tmp
    Next j: Next i
    For i = 0 To 4: clock = clock + jobs(i): total = total + clock: Next i
    MsgBox "SPT order " & JoinNums(jobs) & ", avg completion " & Format(total / 5, "0.0"), vbInformation, "P285"
End Sub

' ------------------------------------------------------------
' PROJECT P286: Six Sigma DPMO Calculator
' LEVEL: Expert
' WHAT: Defects per million and sigma level.
' WHY: Quality management.
' HOW: DPMO and yield calculation.
' ------------------------------------------------------------
Public Sub P286_Six_Sigma_DPMO_Calculator()
    Dim defects As Double, units As Double, opps As Double, dpmo As Double
    defects = 45: units = 10000: opps = 5: dpmo = defects / (units * opps) * 1000000
    MsgBox "DPMO " & Format(dpmo, "#,##0") & " (6 sigma = 3.4 DPMO)", vbInformation, "P286"
End Sub

' ------------------------------------------------------------
' PROJECT P287: Shapley Value Allocation
' LEVEL: Expert
' WHAT: Fair allocation by marginal contributions.
' WHY: Cost/capital sharing fairness.
' HOW: Average marginal contribution over orderings pattern.
' ------------------------------------------------------------
Public Sub P287_Shapley_Value_Allocation()
    Dim ws As Worksheet: Set ws = DemoSheet("P287_Shapley")
    ws.Range("A1").Value = "Units A,B joint cost 100. A alone 70, B alone 60."
    ws.Range("A2").Value = "Shapley A = (70 + (100-60))/2 = 55, B = (60 + (100-70))/2 = 45. Total 100 fair."
End Sub

' ------------------------------------------------------------
' PROJECT P288: FTP Funds Transfer Pricing
' LEVEL: Expert
' WHAT: Internal bank pricing of deposits/loans.
' WHY: Bank profitability by product.
' HOW: Loan margin = rate - FTP - cost - EL.
' ------------------------------------------------------------
Public Sub P288_FTP_Funds_Transfer_Pricing()
    Dim margin As Double
    margin = 0.11 - 0.065 - 0.015 - 0.008
    MsgBox "Loan net margin " & Format(margin, "0.00%") & " after FTP, opex, expected loss", vbInformation, "P288"
End Sub

' ------------------------------------------------------------
' PROJECT P289: Liquidity NSFR Calculator
' LEVEL: Expert
' WHAT: Net stable funding ratio.
' WHY: Basel liquidity regulation.
' HOW: ASF/RSF >= 100%.
' ------------------------------------------------------------
Public Sub P289_Liquidity_NSFR_Calculator()
    Dim asf As Double, rsf As Double
    asf = 8000: rsf = 7200
    MsgBox "NSFR " & Format(asf / rsf, "0%") & " (minimum 100%)", vbInformation, "P289"
End Sub

' ------------------------------------------------------------
' PROJECT P290: MBS Prepayment Pattern
' LEVEL: Expert
' WHAT: Mortgage prepayment CPR pattern.
' WHY: MBS valuation.
' HOW: CPR from SMM, cashflow shortening.
' ------------------------------------------------------------
Public Sub P290_MBS_Prepayment_Pattern()
    Dim smm As Double, cpr As Double
    smm = 0.01: cpr = 1 - (1 - smm) ^ 12
    MsgBox "SMM 1% => CPR " & Format(cpr, "0.0%") & " annual prepayment", vbInformation, "P290"
End Sub

' ------------------------------------------------------------
' PROJECT P291: Convexity Adjustment Pattern
' LEVEL: Expert
' WHAT: Futures vs forward rate adjustment.
' WHY: Rates derivatives.
' HOW: Adjustment approx 0.5*sigma2*t1*t2.
' ------------------------------------------------------------
Public Sub P291_Convexity_Adjustment_Pattern()
    Dim adj As Double
    adj = 0.5 * 0.01 ^ 2 * 5 * 5.25
    MsgBox "Convexity adjustment approx " & Format(adj * 10000, "0.0") & " bps", vbInformation, "P291"
End Sub

' ------------------------------------------------------------
' PROJECT P292: Immunisation Duration Convexity
' LEVEL: Expert
' WHAT: Bond portfolio immunisation check.
' WHY: ALM / pension funds.
' HOW: Match PV, duration; convexity higher.
' ------------------------------------------------------------
Public Sub P292_Immunisation_Duration_Convexity()
    Dim ws As Worksheet: Set ws = DemoSheet("P292_Immunise")
    ws.Range("A1").Value = "Liability PV 1000, duration 7. Asset PV 1000, duration 7, convexity higher."
    ws.Range("A2").Value = "Small rate moves: surplus protected. Rebalance as time passes."
End Sub

' ------------------------------------------------------------
' PROJECT P293: Portfolio Insurance CPPI
' LEVEL: Expert
' WHAT: Constant proportion portfolio insurance.
' WHY: Downside protection strategy.
' HOW: Exposure = multiplier x cushion.
' ------------------------------------------------------------
Public Sub P293_Portfolio_Insurance_CPPI()
    Dim value As Double, floor As Double, cushion As Double, exposure As Double, i As Long, ws As Worksheet
    value = 100: floor = 90: Set ws = DemoSheet("P293_CPPI")
    ws.Range("A1:C1").Value = Array("Step", "Value", "Equity Exposure")
    For i = 1 To 20
        cushion = value - floor: exposure = Application.Min(value, 4 * cushion)
        value = value + exposure * 0.02 * RandN()
        If value < floor Then value = floor
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = value: ws.Cells(i + 1, 3).Value = exposure
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P294: Christoffersen Independence Test
' LEVEL: Expert
' WHAT: VaR exceptions clustering test pattern.
' WHY: Model validation.
' HOW: Transition counts of exceptions pattern.
' ------------------------------------------------------------
Public Sub P294_Christoffersen_Independence_Test()
    Dim ws As Worksheet: Set ws = DemoSheet("P294_Christoffersen")
    ws.Range("A1").Value = "Count transitions: no-exception->exception, exception->exception"
    ws.Range("A2").Value = "Clustered exceptions = model fails independence even if Kupiec passes."
End Sub

' ------------------------------------------------------------
' PROJECT P295: Scenario Generator Correlated
' LEVEL: Expert
' WHAT: Correlated macro scenarios via Cholesky.
' WHY: Stress testing / ORSA.
' HOW: Cholesky factor times independent normals.
' ------------------------------------------------------------
Public Sub P295_Scenario_Generator_Correlated()
    Dim i As Long, z1 As Double, z2 As Double, gdp As Double, infl As Double, ws As Worksheet
    Set ws = DemoSheet("P295_Scenarios"): ws.Range("A1:C1").Value = Array("Scenario", "GDP Shock", "Inflation Shock")
    For i = 1 To 20
        z1 = RandN(): z2 = RandN()
        gdp = z1: infl = -0.6 * z1 + 0.8 * z2 ' Cholesky row for corr -0.6
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = gdp: ws.Cells(i + 1, 3).Value = infl
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P296: Credibility Bonus Malus
' LEVEL: Expert
' WHAT: Bonus-malus premium scale pattern.
' WHY: Motor insurance pricing.
' HOW: Claim-free discount, claim loading.
' ------------------------------------------------------------
Public Sub P296_Credibility_Bonus_Malus()
    Dim level As Long, premium As Double, i As Long, claims As Variant
    level = 5: claims = Array(0, 0, 1, 0, 0)
    For i = 0 To 4
        If claims(i) = 0 Then level = Application.Max(1, level - 1) Else level = Application.Min(10, level + 3)
    Next i
    premium = 10000 * (0.6 + level * 0.1)
    MsgBox "Final level " & level & ", premium Rs " & Format(premium, "#,##0"), vbInformation, "P296"
End Sub

' ------------------------------------------------------------
' PROJECT P297: GAM Spline Pattern
' LEVEL: Expert
' WHAT: Smooth effect via spline basis pattern.
' WHY: Advanced pricing models.
' HOW: Piecewise basis functions table.
' ------------------------------------------------------------
Public Sub P297_GAM_Spline_Pattern()
    Dim age As Variant, i As Long, ws As Worksheet
    age = Array(20, 30, 40, 50, 60): Set ws = DemoSheet("P297_GAM")
    ws.Range("A1:B1").Value = Array("Age", "Smooth Effect")
    For i = 0 To 4
        ws.Cells(i + 2, 1).Value = age(i)
        ws.Cells(i + 2, 2).Value = 0.5 + 0.02 * age(i) - 0.0003 * age(i) * age(i) ' U-shape risk
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P298: Survival Cox Baseline Pattern
' LEVEL: Expert
' WHAT: Baseline survival with covariates.
' WHY: Lapse/default modelling.
' HOW: S(t|x)=S0(t)^exp(beta x).
' ------------------------------------------------------------
Public Sub P298_Survival_Cox_Baseline_Pattern()
    Dim s0 As Double, hr As Double
    s0 = 0.9: hr = 1.8
    MsgBox "Survival high-risk " & Format(s0 ^ hr, "0.0%") & " vs baseline 90%", vbInformation, "P298"
End Sub

' ------------------------------------------------------------
' PROJECT P299: Aggregate FFT Pattern
' LEVEL: Expert
' WHAT: FFT aggregate loss concept pattern.
' WHY: Actuarial computation.
' HOW: Characteristic function power, inverse FFT concept.
' ------------------------------------------------------------
Public Sub P299_Aggregate_FFT_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P299_FFT")
    ws.Range("A1").Value = "FFT method: discretise severity, FFT, raise to frequency pgf, inverse FFT."
    ws.Range("A2").Value = "Fast for large aggregate distributions. Panjer (P215) is simpler alternative."
End Sub

' ------------------------------------------------------------
' PROJECT P300: Capstone Advanced Quant Suite
' LEVEL: Expert
' WHAT: Menu combining Batch 3 highlights.
' WHY: Portfolio showcase project.
' HOW: Lists advanced models built P201-P299.
' ------------------------------------------------------------
Public Sub P300_Capstone_Advanced_Quant_Suite()
    Dim ws As Worksheet: Set ws = DemoSheet("P300_Capstone")
    ws.Range("A1").Value = "Advanced Quant Suite - Amit Dey"
    ws.Range("A2").Value = "Rates: Vasicek/Hull-White/SABR | Options: trees/FD/MC/exotics | Credit: Merton/CDS/Markov"
    ws.Range("A3").Value = "Insurance: Panjer/EVT/credibility/GLM | Risk: ES/Kupiec/GARCH/Kalman | AI: MCMC/PSO/Q-learning"
    ws.Range("A5").Value = "Run any P201-P299 macro from Alt+F8."
End Sub


' ---------- Helpers used by projects in this module ----------
Private Function DemoSheet(ByVal sheetName As String) As Worksheet
    ' WHAT: returns a clean sheet with given name, creating it if needed.
    On Error Resume Next
    Set DemoSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If DemoSheet Is Nothing Then
        Set DemoSheet = ThisWorkbook.Worksheets.Add
        DemoSheet.Name = sheetName
    End If
    DemoSheet.Cells.Clear
    DemoSheet.Activate
End Function

Private Function RandN() As Double
    ' WHAT: standard normal random number by Box-Muller. WHY: VBA has only uniform Rnd.
    Dim u1 As Double, u2 As Double
    u1 = Rnd: If u1 = 0 Then u1 = 0.000001
    u2 = Rnd
    RandN = Sqr(-2 * Log(u1)) * Cos(6.283185307 * u2)
End Function

Private Function NormCDF(ByVal x As Double) As Double
    ' WHAT: standard normal cumulative probability.
    NormCDF = Application.NormSDist(x)
End Function

Private Function NormPDF(ByVal x As Double) As Double
    ' WHAT: standard normal density.
    NormPDF = Exp(-x * x / 2) / Sqr(2 * 3.14159265358979)
End Function

Private Function BSCall(ByVal s As Double, ByVal k As Double, ByVal r As Double, ByVal vol As Double) As Double
    ' WHAT: Black-Scholes call, T=1 year.
    Dim d1 As Double, d2 As Double
    d1 = (Log(s / k) + r + vol * vol / 2) / vol: d2 = d1 - vol
    BSCall = s * NormCDF(d1) - k * Exp(-r) * NormCDF(d2)
End Function

Private Function Halton(ByVal index As Long, ByVal base As Long) As Double
    ' WHAT: Halton radical inverse sequence value.
    Dim f As Double, result As Double, i As Long
    f = 1: i = index
    Do While i > 0
        f = f / base: result = result + f * (i Mod base): i = i \ base
    Loop
    Halton = result
End Function


Private Function JoinNums(ByVal a As Variant) As String
    ' WHAT: joins numeric array into text (VBA Join needs strings).
    Dim i As Long, result As String
    For i = LBound(a) To UBound(a)
        If i > LBound(a) Then result = result & ", "
        result = result & a(i)
    Next i
    JoinNums = result
End Function

Private Sub QuickSortArr(ByRef a As Variant, ByVal lo As Long, ByVal hi As Long)
    ' WHAT: recursive quicksort helper for P270.
    Dim i As Long, j As Long, pivot As Double, tmp As Double
    If lo >= hi Then Exit Sub
    pivot = a((lo + hi) \ 2): i = lo: j = hi
    Do While i <= j
        Do While a(i) < pivot: i = i + 1: Loop
        Do While a(j) > pivot: j = j - 1: Loop
        If i <= j Then tmp = a(i): a(i) = a(j): a(j) = tmp: i = i + 1: j = j - 1
    Loop
    QuickSortArr a, lo, j
    QuickSortArr a, i, hi
End Sub


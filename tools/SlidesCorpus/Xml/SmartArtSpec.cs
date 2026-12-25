using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>A node of a diagram.</summary>
public sealed record Node(string Text, params Node[] Children);

/// <summary>
/// A SmartArt diagram: list, process, hierarchy or cycle, written with its data, its layout definition and the drawing PowerPoint keeps
/// beside them. The drawing is computed here in the manner of each layout.
/// </summary>
public sealed record SmartArtSpec(string Kind, params Node[] Nodes)
{
    private const string D = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string Urn = "urn:microsoft.com/office/officeart/2005/8/";

    /// <summary>Size of the text as PowerPoint finds it when it lays the diagram out again; 0 = estimated.</summary>
    public double TextSize { get; init; }

    private string LayoutId => Urn + "layout/" + Kind switch { "list" => "default", "process" => "process1", "hierarchy" => "hierarchy1", _ => "cycle2" };

    private string Category => Kind;

    private sealed record Box(string Id, string Preset, double X, double Y, double W, double H, string Text, double Rot = 0, string Adj = "", bool Arrow = false, bool Line = false, string Geometry = "");

    private static double FontSize(string text, double w, double h)
    {
        for (var size = 40.0; size > 8; size--)
        {
            var words = text.Split(' ');
            var perLine = w / (size * 0.52);
            if (words.Max(t => t.Length) > perLine) continue;
            var lines = Math.Ceiling(text.Length / perLine * 1.15);
            if (lines * size * 1.1 < h) return size;
        }
        return 8;
    }

    public (string Data, string Drawing) Write(Deck deck, string drawingRid, double w, double h)
    {
        var points = new StringBuilder();
        var links = new StringBuilder();
        var boxes = new List<Box>();
        var doc = deck.NewGuid();
        points.Append($"<dgm:pt modelId=\"{doc}\" type=\"doc\"><dgm:prSet loTypeId=\"{LayoutId}\" loCatId=\"{Category}\" qsTypeId=\"{Urn}quickstyle/simple1\" qsCatId=\"simple\" csTypeId=\"{Urn}colors/accent1_2\" csCatId=\"accent1\" phldr=\"0\"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p></dgm:t></dgm:pt>");
        var ids = new Dictionary<Node, (string Point, string Sibling)>(ReferenceEqualityComparer.Instance);
        void AddNodes(Node[] nodes, string parent)
        {
            for (var i = 0; i < nodes.Length; i++)
            {
                string id = deck.NewGuid(), par = deck.NewGuid(), sib = deck.NewGuid(), link = deck.NewGuid();
                ids[nodes[i]] = (id, sib);
                points.Append($"<dgm:pt modelId=\"{id}\"><dgm:prSet phldr=\"0\"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/>{Txt.P(nodes[i].Text)}</dgm:t></dgm:pt>");
                foreach (var (which, type) in new[] { (par, "parTrans"), (sib, "sibTrans") })
                    points.Append($"<dgm:pt modelId=\"{which}\" type=\"{type}\" cxnId=\"{link}\"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p></dgm:t></dgm:pt>");
                links.Append($"<dgm:cxn modelId=\"{link}\" srcId=\"{parent}\" destId=\"{id}\" srcOrd=\"{i}\" destOrd=\"0\" parTransId=\"{par}\" sibTransId=\"{sib}\"/>");
                AddNodes(nodes[i].Children, id);
            }
        }
        AddNodes(Nodes, doc);

        // Presentation points: the root of the layout and one for every shape drawn.
        var root = deck.NewGuid();
        var rootName = Kind switch { "list" => "diagram", "process" => "Name0", "hierarchy" => "hierChild1", _ => "cycle" };
        points.Append($"<dgm:pt modelId=\"{root}\" type=\"pres\"><dgm:prSet presAssocID=\"{doc}\" presName=\"{rootName}\" presStyleCnt=\"0\"/><dgm:spPr/></dgm:pt>");
        links.Append($"<dgm:cxn modelId=\"{deck.NewGuid()}\" type=\"presOf\" srcId=\"{doc}\" destId=\"{root}\" srcOrd=\"0\" destOrd=\"0\" presId=\"{LayoutId}\"/>");
        var order = 0;
        string Present(string of, string name, string label, int index, int count)
        {
            var id = deck.NewGuid();
            points.Append($"<dgm:pt modelId=\"{id}\" type=\"pres\"><dgm:prSet presAssocID=\"{of}\" presName=\"{name}\" presStyleLbl=\"{label}\" presStyleIdx=\"{index}\" presStyleCnt=\"{count}\"/><dgm:spPr/></dgm:pt>");
            links.Append($"<dgm:cxn modelId=\"{deck.NewGuid()}\" type=\"presParOf\" srcId=\"{root}\" destId=\"{id}\" srcOrd=\"{order++}\" destOrd=\"0\" presId=\"{LayoutId}\"/>");
            links.Append($"<dgm:cxn modelId=\"{deck.NewGuid()}\" type=\"presOf\" srcId=\"{of}\" destId=\"{id}\" srcOrd=\"0\" destOrd=\"0\" presId=\"{LayoutId}\"/>");
            return id;
        }

        var n = Nodes.Length;
        switch (Kind)
        {
            case "list":
            {
                var perRow = 1;
                double nw = 0;
                for (var c = 1; c <= n; c++)
                {
                    var rows = (n + c - 1) / c;
                    var fit = Math.Min(w / (c + (c - 1) * 0.1), h / (rows * 0.6 + (rows - 1) * 0.1));
                    if (fit > nw) (nw, perRow) = (fit, c);
                }
                var nh = nw * 0.6;
                var count = (n + perRow - 1) / perRow;
                var top = (h - count * nh - (count - 1) * nw * 0.1) / 2;
                for (var i = 0; i < n; i++)
                {
                    var row = i / perRow;
                    var inRow = Math.Min(perRow, n - row * perRow);
                    var left = (w - inRow * nw - (inRow - 1) * nw * 0.1) / 2;
                    boxes.Add(new(Present(ids[Nodes[i]].Point, "node", "node1", i, n), "rect", left + i % perRow * nw * 1.1, top + row * (nh + nw * 0.1), nw, nh, Nodes[i].Text));
                }
                break;
            }
            case "process":
            {
                var nw = w / (n + (n - 1) * 0.4);
                var nh = Math.Min(nw * 0.6, h);
                for (var i = 0; i < n; i++)
                {
                    boxes.Add(new(Present(ids[Nodes[i]].Point, "node", "node1", i, n), "roundRect", i * nw * 1.4, (h - nh) / 2, nw, nh, Nodes[i].Text, Adj: "adj=10000"));
                    if (i < n - 1) boxes.Add(new(Present(ids[Nodes[i]].Sibling, "sibTrans", "sibTrans2D1", i, n - 1), "rightArrow", i * nw * 1.4 + nw * 1.1, h / 2 - nw * 0.124, nw * 0.212, nw * 0.248, "", Adj: "adj1=60000;adj2=50000", Arrow: true));
                }
                break;
            }
            case "cycle":
            {
                // Half a box of room between two boxes; the ring touches the top.
                double half = Math.PI / n, reach = 0.75 / Math.Sin(half), low = n % 2 == 0 ? 1 : Math.Cos(half), d = h / (reach * (1 + low) + 1), r = reach * d, middle = r + d / 2;
                for (var i = 0; i < n; i++)
                {
                    var a = 2 * Math.PI * i / n;
                    boxes.Add(new(Present(ids[Nodes[i]].Point, "node", "node1", i, n), "ellipse", w / 2 + r * Math.Sin(a) - d / 2, middle - r * Math.Cos(a) - d / 2, d, d, Nodes[i].Text));
                    var m = 2 * Math.PI * (i + 0.5) / n;
                    double aw = d * 0.402, ah = d * 0.325, ar = r * Math.Cos(half);
                    boxes.Add(new(Present(ids[Nodes[i]].Sibling, "sibTrans", "sibTrans2D1", i, n), "rightArrow", w / 2 + ar * Math.Sin(m) - aw / 2, middle - ar * Math.Cos(m) - ah / 2, aw, ah, "", Rot: (m * 180 / Math.PI) % 360, Adj: "adj1=60000;adj2=50000", Arrow: true));
                }
                break;
            }
            default:
            {
                int Leaves(Node node) => node.Children.Length == 0 ? 1 : node.Children.Sum(Leaves);
                int Depth(Node node) => 1 + (node.Children.Length == 0 ? 0 : node.Children.Max(Depth));
                int leaves = Nodes.Sum(Leaves), depth = Nodes.Max(Depth), index = 0;
                double nw = Math.Min(w / (leaves * 1.2 - 0.2), h / (depth * 0.84 - 0.24)), nh = nw * 0.6, gap = nh * 0.4;
                double top = (h - depth * nh - (depth - 1) * gap) / 2, start = (w - (leaves * 1.2 - 0.2) * nw) / 2 - nw * 0.1;
                var lines = new List<Box>();
                var texts = new List<Box>();
                double Place(Node node, double left, int level)
                {
                    var span = Leaves(node) * nw * 1.2;
                    var y = top + level * (nh + gap);
                    double cx = left + span / 2;
                    texts.Add(new(Present(ids[node].Point, "text", level == 0 ? "node0" : "node" + (level + 1), index++, 0), "roundRect", cx - nw / 2, y, nw, nh, node.Text, Adj: "adj=10000"));
                    var at = left;
                    foreach (var child in node.Children)
                    {
                        var childX = Place(child, at, level + 1);
                        at += Leaves(child) * nw * 1.2;
                        double x0 = Math.Min(cx, childX), lw = Math.Abs(childX - cx);
                        long W = Xt.Emu(lw), H = Xt.Emu(gap), half = H / 2;
                        var (sx, ex) = childX >= cx ? (0L, W) : (W, 0L);
                        lines.Add(new(Present(ids[child].Point, "Name10", "parChTrans1D2", index, 0), "", x0, y + nh, lw, gap, "", Line: true,
                            Geometry: $"<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><a:pathLst><a:path w=\"{Math.Max(W, 1)}\" h=\"{H}\"><a:moveTo><a:pt x=\"{sx}\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"{sx}\" y=\"{half}\"/></a:lnTo><a:lnTo><a:pt x=\"{ex}\" y=\"{half}\"/></a:lnTo><a:lnTo><a:pt x=\"{ex}\" y=\"{H}\"/></a:lnTo></a:path></a:pathLst></a:custGeom>"));
                    }
                    return cx;
                }
                var x = start;
                foreach (var node in Nodes) { Place(node, x, 0); x += Leaves(node) * nw * 1.2; }
                boxes.AddRange(lines);
                boxes.AddRange(texts);
                break;
            }
        }

        var ext = $"<dgm:extLst><a:ext uri=\"http://schemas.microsoft.com/office/drawing/2008/diagram\"><dsp:dataModelExt xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" relId=\"{drawingRid}\" minVer=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"/></a:ext></dgm:extLst>";
        var data = $"{Ns.Head}<dgm:dataModel xmlns:dgm=\"{D}\" xmlns:a=\"{Ns.A}\"><dgm:ptLst>{points}</dgm:ptLst><dgm:cxnLst>{links}</dgm:cxnLst><dgm:bg/><dgm:whole/>{ext}</dgm:dataModel>";
        return (data, DrawingXml(boxes, TextSize));
    }

    private static string DrawingXml(List<Box> boxes, double textSize)
    {
        const string zero = "<a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/>";
        var withText = boxes.Where(b => b.Text.Length > 0).ToArray();
        // All boxes share the size of the text that needs the smallest.
        var size = textSize > 0 ? textSize : withText.Length == 0 ? 12 : withText.Min(b => FontSize(b.Text, b.W * (b.Preset == "ellipse" ? 0.7 : 0.9), b.H * (b.Preset == "ellipse" ? 0.7 : 0.9)));
        var sb = new StringBuilder($"{Ns.Head}<dsp:drawing xmlns:dgm=\"{D}\" xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" xmlns:a=\"{Ns.A}\"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id=\"0\" name=\"\"/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>");
        foreach (var b in boxes)
        {
            var fill = b.Line ? Dml.NoFill : Dml.Solid(b.Arrow ? "accent1 tint=60000 hueOff=0 satOff=0 lumOff=0 alphaOff=0" : "accent1 hueOff=0 satOff=0 lumOff=0 alphaOff=0");
            var line = b.Arrow ? "<a:ln><a:noFill/></a:ln><a:effectLst/>" : $"<a:ln w=\"12700\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{Dml.Solid(b.Line ? "accent1 shade=60000 hueOff=0 satOff=0 lumOff=0 alphaOff=0" : "lt1 hueOff=0 satOff=0 lumOff=0 alphaOff=0")}<a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln><a:effectLst/>";
            sb.Append($"<dsp:sp modelId=\"{b.Id}\"><dsp:nvSpPr><dsp:cNvPr id=\"0\" name=\"\"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>{Xt.Xfrm(b.X, b.Y, b.W, b.H, b.Rot)}{(b.Geometry.Length > 0 ? b.Geometry : Dml.Prst(b.Preset, b.Adj))}{fill}{line}</dsp:spPr>");
            sb.Append($"<dsp:style><a:lnRef idx=\"2\">{zero}</a:lnRef><a:fillRef idx=\"{(b.Line ? 0 : 1)}\">{zero}</a:fillRef><a:effectRef idx=\"0\">{zero}</a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></dsp:style>");
            if (b.Text.Length > 0)
            {
                var inset = Xt.Emu(size * 0.3);
                var round = b.Preset == "ellipse" ? b.W * 0.1464 : b.Preset == "roundRect" ? Math.Min(b.W, b.H) * 0.0293 : 0;
                sb.Append($"<dsp:txBody><a:bodyPr spcFirstLastPara=\"0\" vert=\"horz\" wrap=\"square\" lIns=\"{inset}\" tIns=\"{inset}\" rIns=\"{inset}\" bIns=\"{inset}\" numCol=\"1\" spcCol=\"1270\" anchor=\"ctr\" anchorCtr=\"0\"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL=\"0\" lvl=\"0\" indent=\"0\" algn=\"ctr\" defTabSz=\"{(int)(size * 5650)}\"><a:lnSpc><a:spcPct val=\"90000\"/></a:lnSpc><a:spcBef><a:spcPct val=\"0\"/></a:spcBef><a:spcAft><a:spcPct val=\"35000\"/></a:spcAft><a:buNone/></a:pPr><a:r><a:rPr lang=\"{Txt.Lang}\" sz=\"{(int)(size * 100)}\" kern=\"1200\" dirty=\"0\"/><a:t>{Xt.Esc(b.Text)}</a:t></a:r></a:p></dsp:txBody>{Xt.Xfrm(b.X + round, b.Y + round, b.W - 2 * round, b.H - 2 * round, tag: "dsp:txXfrm")}");
            }
            else if (b.Arrow) sb.Append($"<dsp:txBody><a:bodyPr spcFirstLastPara=\"0\" vert=\"horz\" wrap=\"square\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" numCol=\"1\" spcCol=\"1270\" anchor=\"ctr\" anchorCtr=\"0\"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL=\"0\" lvl=\"0\" indent=\"0\" algn=\"ctr\"><a:buNone/></a:pPr><a:endParaRPr lang=\"{Txt.Lang}\" sz=\"{(int)(size * 80)}\" kern=\"1200\"/></a:p></dsp:txBody>{Xt.Xfrm(b.X, b.Y + b.H * 0.2, b.W * 0.7, b.H * 0.6, b.Rot, tag: "dsp:txXfrm")}");
            sb.Append("</dsp:sp>");
        }
        return sb.Append("</dsp:spTree></dsp:drawing>").ToString();
    }

    /// <summary>The layout definition: the rules by which PowerPoint would lay the diagram out again.</summary>
    public string LayoutXml()
    {
        const string blip = "<dgm:shape r:blip=\"\"><dgm:adjLst/></dgm:shape>";
        static string Shape(string type, string adj = "") => $"<dgm:shape type=\"{type}\" r:blip=\"\"><dgm:adjLst>{adj}</dgm:adjLst></dgm:shape>";
        const string margins = "<dgm:constr type=\"lMarg\" refType=\"primFontSz\" fact=\"0.3\"/><dgm:constr type=\"rMarg\" refType=\"primFontSz\" fact=\"0.3\"/><dgm:constr type=\"tMarg\" refType=\"primFontSz\" fact=\"0.3\"/><dgm:constr type=\"bMarg\" refType=\"primFontSz\" fact=\"0.3\"/>";
        const string shrink = "<dgm:ruleLst><dgm:rule type=\"primFontSz\" val=\"5\" fact=\"NaN\" max=\"NaN\"/></dgm:ruleLst>";
        const string bullets = "<dgm:varLst><dgm:bulletEnabled val=\"1\"/></dgm:varLst>";
        var sample = "<dgm:dataModel><dgm:ptLst><dgm:pt modelId=\"0\" type=\"doc\"/><dgm:pt modelId=\"1\"><dgm:prSet phldr=\"1\"/></dgm:pt><dgm:pt modelId=\"2\"><dgm:prSet phldr=\"1\"/></dgm:pt></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId=\"3\" srcId=\"0\" destId=\"1\" srcOrd=\"0\" destOrd=\"0\"/><dgm:cxn modelId=\"4\" srcId=\"0\" destId=\"2\" srcOrd=\"1\" destOrd=\"0\"/></dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>";
        // A box over the row of its children, which are laid out by whatever stands in for them.
        string Root(int n, string children) => $"<dgm:layoutNode name=\"hierRoot{n}\"><dgm:alg type=\"hierRoot\"/>{blip}<dgm:presOf/><dgm:constrLst><dgm:constr type=\"bendDist\" for=\"des\" ptType=\"parTrans\" refType=\"sp\" fact=\"0.5\"/></dgm:constrLst><dgm:ruleLst/><dgm:layoutNode name=\"text{n}\"><dgm:varLst><dgm:chPref val=\"3\"/></dgm:varLst><dgm:alg type=\"tx\"/>{Shape("roundRect", "<dgm:adj idx=\"1\" val=\"0.1\"/>")}<dgm:presOf axis=\"self\"/><dgm:constrLst>{margins}</dgm:constrLst>{shrink}</dgm:layoutNode><dgm:layoutNode name=\"hierChild{n + 1}\"><dgm:alg type=\"hierChild\"><dgm:param type=\"linDir\" val=\"fromL\"/></dgm:alg>{blip}<dgm:presOf/><dgm:constrLst/><dgm:ruleLst/>{children}</dgm:layoutNode></dgm:layoutNode>";
        var body = Kind switch
        {
            "list" => "<dgm:layoutNode name=\"diagram\"><dgm:varLst><dgm:dir/><dgm:resizeHandles val=\"exact\"/></dgm:varLst><dgm:choose name=\"Name0\"><dgm:if name=\"Name1\" func=\"var\" arg=\"dir\" op=\"equ\" val=\"norm\"><dgm:alg type=\"snake\"><dgm:param type=\"grDir\" val=\"tL\"/><dgm:param type=\"flowDir\" val=\"row\"/><dgm:param type=\"contDir\" val=\"sameDir\"/><dgm:param type=\"off\" val=\"ctr\"/></dgm:alg></dgm:if><dgm:else name=\"Name2\"><dgm:alg type=\"snake\"><dgm:param type=\"grDir\" val=\"tR\"/><dgm:param type=\"flowDir\" val=\"row\"/><dgm:param type=\"contDir\" val=\"sameDir\"/><dgm:param type=\"off\" val=\"ctr\"/></dgm:alg></dgm:else></dgm:choose>"
                + blip + "<dgm:presOf/><dgm:constrLst><dgm:constr type=\"w\" for=\"ch\" forName=\"node\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"node\" refType=\"w\" refFor=\"ch\" refForName=\"node\" fact=\"0.6\"/><dgm:constr type=\"w\" for=\"ch\" forName=\"sibTrans\" refType=\"w\" refFor=\"ch\" refForName=\"node\" fact=\"0.1\"/><dgm:constr type=\"sp\" refType=\"w\" refFor=\"ch\" refForName=\"sibTrans\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"node\" op=\"equ\" val=\"65\"/></dgm:constrLst><dgm:ruleLst/>"
                + $"<dgm:forEach name=\"Name3\" axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"node\">{bullets}<dgm:alg type=\"tx\"/>{Shape("rect")}<dgm:presOf axis=\"desOrSelf\" ptType=\"node\"/><dgm:constrLst>{margins}</dgm:constrLst>{shrink}</dgm:layoutNode><dgm:forEach name=\"Name4\" axis=\"followSib\" ptType=\"sibTrans\" cnt=\"1\"><dgm:layoutNode name=\"sibTrans\"><dgm:alg type=\"sp\"/>{blip}<dgm:presOf/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:forEach></dgm:layoutNode>",
            "process" => "<dgm:layoutNode name=\"Name0\"><dgm:varLst><dgm:dir/><dgm:resizeHandles val=\"exact\"/></dgm:varLst><dgm:alg type=\"lin\"/>" + blip
                + "<dgm:presOf/><dgm:constrLst><dgm:constr type=\"w\" for=\"ch\" ptType=\"node\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" ptType=\"node\" op=\"equ\"/><dgm:constr type=\"primFontSz\" for=\"ch\" ptType=\"node\" op=\"equ\" val=\"65\"/><dgm:constr type=\"w\" for=\"ch\" ptType=\"sibTrans\" refType=\"w\" refFor=\"ch\" refPtType=\"node\" fact=\"0.4\"/><dgm:constr type=\"h\" for=\"ch\" ptType=\"sibTrans\" op=\"equ\"/></dgm:constrLst><dgm:ruleLst/>"
                + $"<dgm:forEach name=\"nodesForEach\" axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"node\">{bullets}<dgm:alg type=\"tx\"/>{Shape("roundRect", "<dgm:adj idx=\"1\" val=\"0.1\"/>")}<dgm:presOf axis=\"desOrSelf\" ptType=\"node\"/><dgm:constrLst><dgm:constr type=\"h\" refType=\"w\" fact=\"0.6\"/>{margins}</dgm:constrLst>{shrink}</dgm:layoutNode>"
                + $"<dgm:forEach name=\"sibTransForEach\" axis=\"followSib\" ptType=\"sibTrans\" cnt=\"1\"><dgm:layoutNode name=\"sibTrans\"><dgm:alg type=\"conn\"><dgm:param type=\"begPts\" val=\"auto\"/><dgm:param type=\"endPts\" val=\"auto\"/></dgm:alg>{Shape("conn")}<dgm:presOf axis=\"self\"/><dgm:constrLst><dgm:constr type=\"h\" refType=\"w\" fact=\"0.62\"/><dgm:constr type=\"connDist\"/><dgm:constr type=\"begPad\" refType=\"connDist\" fact=\"0.25\"/><dgm:constr type=\"endPad\" refType=\"connDist\" fact=\"0.22\"/></dgm:constrLst><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:forEach></dgm:layoutNode>",
            "cycle" => "<dgm:layoutNode name=\"cycle\"><dgm:varLst><dgm:dir/><dgm:resizeHandles val=\"exact\"/></dgm:varLst><dgm:alg type=\"cycle\"><dgm:param type=\"stAng\" val=\"0\"/><dgm:param type=\"spanAng\" val=\"360\"/></dgm:alg>" + blip
                + "<dgm:presOf/><dgm:constrLst><dgm:constr type=\"w\" for=\"ch\" ptType=\"node\" refType=\"w\"/><dgm:constr type=\"w\" for=\"ch\" ptType=\"sibTrans\" refType=\"w\" refFor=\"ch\" refPtType=\"node\" fact=\"0.5\"/><dgm:constr type=\"sibSp\" refType=\"w\" refFor=\"ch\" refPtType=\"node\" fact=\"0.5\"/><dgm:constr type=\"primFontSz\" for=\"ch\" ptType=\"node\" op=\"equ\" val=\"65\"/></dgm:constrLst><dgm:ruleLst/>"
                + $"<dgm:forEach name=\"nodesForEach\" axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"node\">{bullets}<dgm:alg type=\"tx\"/>{Shape("ellipse")}<dgm:presOf axis=\"desOrSelf\" ptType=\"node\"/><dgm:constrLst><dgm:constr type=\"h\" refType=\"w\"/>{margins}</dgm:constrLst>{shrink}</dgm:layoutNode>"
                + $"<dgm:forEach name=\"sibTransForEach\" axis=\"followSib\" ptType=\"sibTrans\" hideLastTrans=\"0\" cnt=\"1\"><dgm:layoutNode name=\"sibTrans\"><dgm:alg type=\"conn\"><dgm:param type=\"begPts\" val=\"auto\"/><dgm:param type=\"endPts\" val=\"auto\"/></dgm:alg>{Shape("conn")}<dgm:presOf axis=\"self\"/><dgm:constrLst><dgm:constr type=\"h\" refType=\"w\" fact=\"0.65\"/><dgm:constr type=\"connDist\"/><dgm:constr type=\"begPad\" refType=\"connDist\" fact=\"0.1\"/><dgm:constr type=\"endPad\" refType=\"connDist\" fact=\"0.1\"/></dgm:constrLst><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:forEach></dgm:layoutNode>",
            _ => "<dgm:layoutNode name=\"hierChild1\"><dgm:varLst><dgm:chPref val=\"1\"/><dgm:dir/><dgm:animOne val=\"branch\"/><dgm:animLvl val=\"lvl\"/><dgm:resizeHandles/></dgm:varLst><dgm:alg type=\"hierChild\"><dgm:param type=\"linDir\" val=\"fromL\"/></dgm:alg>" + blip
                + "<dgm:presOf/><dgm:constrLst><dgm:constr type=\"primFontSz\" for=\"des\" ptType=\"node\" op=\"equ\" val=\"65\"/><dgm:constr type=\"w\" for=\"des\" forName=\"text1\" refType=\"w\"/><dgm:constr type=\"h\" for=\"des\" forName=\"text1\" refType=\"w\" refFor=\"des\" refForName=\"text1\" fact=\"0.6\"/><dgm:constr type=\"w\" for=\"des\" forName=\"text2\" refType=\"w\" refFor=\"des\" refForName=\"text1\"/><dgm:constr type=\"h\" for=\"des\" forName=\"text2\" refType=\"h\" refFor=\"des\" refForName=\"text1\"/><dgm:constr type=\"sibSp\" refType=\"w\" refFor=\"des\" refForName=\"text1\" fact=\"0.2\"/><dgm:constr type=\"sibSp\" for=\"des\" forName=\"hierChild2\" refType=\"sibSp\"/><dgm:constr type=\"sibSp\" for=\"des\" forName=\"hierChild3\" refType=\"sibSp\"/><dgm:constr type=\"sp\" for=\"des\" forName=\"hierRoot1\" refType=\"h\" refFor=\"des\" refForName=\"text1\" fact=\"0.4\"/><dgm:constr type=\"sp\" for=\"des\" forName=\"hierRoot2\" refType=\"sp\" refFor=\"des\" refForName=\"hierRoot1\"/></dgm:constrLst><dgm:ruleLst/>"
                + $"<dgm:forEach name=\"tops\" axis=\"ch\" ptType=\"node\">{Root(1, "<dgm:forEach name=\"repeat\" axis=\"ch\"><dgm:forEach name=\"lines\" axis=\"self\" ptType=\"parTrans\" cnt=\"1\"><dgm:layoutNode name=\"Name10\"><dgm:alg type=\"conn\"><dgm:param type=\"dim\" val=\"1D\"/><dgm:param type=\"endSty\" val=\"noArr\"/><dgm:param type=\"connRout\" val=\"bend\"/><dgm:param type=\"bendPt\" val=\"end\"/><dgm:param type=\"begPts\" val=\"bCtr\"/><dgm:param type=\"endPts\" val=\"tCtr\"/><dgm:param type=\"dstNode\" val=\"text2\"/></dgm:alg><dgm:shape type=\"conn\" r:blip=\"\" zOrderOff=\"-999\"><dgm:adjLst/></dgm:shape><dgm:presOf axis=\"self\"/><dgm:constrLst><dgm:constr type=\"begPad\"/><dgm:constr type=\"endPad\"/></dgm:constrLst><dgm:ruleLst/></dgm:layoutNode></dgm:forEach><dgm:forEach name=\"nodes\" axis=\"self\" ptType=\"node\">" + Root(2, "<dgm:forEach name=\"again\" ref=\"repeat\"/>") + "</dgm:forEach></dgm:forEach>")}</dgm:forEach></dgm:layoutNode>",
        };
        return $"{Ns.Head}<dgm:layoutDef xmlns:dgm=\"{D}\" xmlns:a=\"{Ns.A}\" xmlns:r=\"{Ns.R}\" uniqueId=\"{LayoutId}\"><dgm:title val=\"\"/><dgm:desc val=\"\"/><dgm:catLst><dgm:cat type=\"{Category}\" pri=\"1000\"/></dgm:catLst><dgm:sampData>{sample}</dgm:sampData><dgm:styleData>{sample}</dgm:styleData><dgm:clrData>{sample}</dgm:clrData>{body}</dgm:layoutDef>";
    }

    private static readonly string[] Labels = ["node0", "lnNode1", "vennNode1", "alignNode1", "node1", "node2", "node3", "node4", "fgImgPlace1", "alignImgPlace1", "bgImgPlace1", "sibTrans2D1", "fgSibTrans2D1", "bgSibTrans2D1", "sibTrans1D1", "callout", "asst0", "asst1", "asst2", "asst3", "asst4", "parChTrans2D1", "parChTrans2D2", "parChTrans2D3", "parChTrans2D4", "parChTrans1D1", "parChTrans1D2", "parChTrans1D3", "parChTrans1D4", "fgAcc1", "conFgAcc1", "alignAcc1", "trAlignAcc1", "bgAcc1", "solidFgAcc1", "solidAlignAcc1", "solidBgAcc1", "fgAccFollowNode1", "alignAccFollowNode1", "bgAccFollowNode1", "fgAcc0", "fgAcc2", "fgAcc3", "fgAcc4", "bgShp", "dkBgShp", "trBgShp", "fgShp", "revTx"];

    public static string StyleXml()
    {
        const string scene = "<dgm:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/>", zero = "<a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/>";
        return $"{Ns.Head}<dgm:styleDef xmlns:dgm=\"{D}\" xmlns:a=\"{Ns.A}\" uniqueId=\"{Urn}quickstyle/simple1\"><dgm:title val=\"\"/><dgm:desc val=\"\"/><dgm:catLst><dgm:cat type=\"simple\" pri=\"10100\"/></dgm:catLst><dgm:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></dgm:scene3d>"
            + string.Concat(Labels.Select(l => $"<dgm:styleLbl name=\"{l}\">{scene}<dgm:style><a:lnRef idx=\"{(l.Contains("sibTrans2D", StringComparison.OrdinalIgnoreCase) || l == "revTx" ? 0 : 2)}\">{zero}</a:lnRef><a:fillRef idx=\"{(l.Contains("1D", StringComparison.Ordinal) || l == "revTx" ? 0 : 1)}\">{zero}</a:fillRef><a:effectRef idx=\"0\">{zero}</a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></dgm:style></dgm:styleLbl>")) + "</dgm:styleDef>";
    }

    public static string ColorsXml() => $"{Ns.Head}<dgm:colorsDef xmlns:dgm=\"{D}\" xmlns:a=\"{Ns.A}\" uniqueId=\"{Urn}colors/accent1_2\"><dgm:title val=\"\"/><dgm:desc val=\"\"/><dgm:catLst><dgm:cat type=\"accent1\" pri=\"11200\"/></dgm:catLst>"
        + string.Concat(Labels.Select(l => $"<dgm:styleLbl name=\"{l}\"><dgm:fillClrLst meth=\"repeat\">{Dml.Clr(l.Contains("ibTrans2D", StringComparison.Ordinal) ? "accent1 tint=60000" : "accent1")}</dgm:fillClrLst><dgm:linClrLst meth=\"repeat\">{Dml.Clr(l.Contains("1D", StringComparison.Ordinal) ? "accent1 shade=60000" : "lt1")}</dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst/><dgm:txEffectClrLst/></dgm:styleLbl>")) + "</dgm:colorsDef>";
}

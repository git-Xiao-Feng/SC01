// sc01freight - SC01 运费 CLI 计算器（纯 Go stdlib）
package main

import (
	"archive/zip"
	"bufio"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"regexp"
	"sort"
	"strconv"
	"strings"
)

// ====================== 数据结构 ======================

type Kind int

const (
	KindWarehouse Kind = iota // 海外仓（FBA 与第三方仓）
	KindPrivate               // 私人地址（按邮编）
)

func (k Kind) String() string {
	if k == KindWarehouse {
		return "海外仓"
	}
	return "私人地址"
}

type Destination struct {
	Kind       Kind
	Name       string
	Codes      []string  // 仅仓库
	PostMin    int       // 仅私人
	PostMax    int       // 仅私人
	TierPrices []float64 // 6 个：22/50/100/300/500/1000
	TierThresh []float64 // 同步 [22,50,100,300,500,1000]
	LeadTime   string
}

// ====================== 额外计费（仅私人地址） ======================

// 偏远附加费档
type RemoteTier struct {
	PerKG     float64 // 5 或 10 (CNY/KG)
	Postcodes []int   // 命中此档的邮编集合
}

// 超重段（计费重 → 收费，按件，可叠加）
type OverweightTier struct {
	MinBillable float64 // 30 / 50 / 80
	Fee         float64 // 100 / 150 / 300
}

// 超长段（单边超长 → 收费，按件，单档）
type OversizeTier struct {
	MinSide float64 // 110 / 200 / 300 / 400 / 500 / 600
	MaxSide float64 // 199 / 299 / 399 / 499 / 599 / +Inf
	Fee     float64 // 100 / 300 / 800 / 1000 / 1400 / 2250
}

// 重卡卸货服务：必选条件
type HeavyRequired struct {
	MinBillable float64
	MinSide     float64 // 0 = 仅看重量
	Desc        string
}

type Surcharges struct {
	Remote           []RemoteTier
	OverweightTiers  []OverweightTier
	OversizeTiers    []OversizeTier
	TailLiftFee      float64
	TailLiftMinBil   float64
	HeavyFee         float64
	HeavyMinBil      float64
	HeavyMinSide     float64
	HeavyRequireds   []HeavyRequired
}

// 一张表解析后的全部数据
type SC01Data struct {
	Destinations []Destination
	Surcharges   Surcharges
}

// ====================== 文件匹配 ======================

var xlsxRe = regexp.MustCompile(`^世诚澳洲价格表.*\.xlsx$`)

func findXLSX() (string, error) {
	entries, err := os.ReadDir(".")
	if err != nil {
		return "", fmt.Errorf("读取当前目录失败: %w", err)
	}
	var matches []string
	for _, e := range entries {
		if e.IsDir() {
			continue
		}
		if xlsxRe.MatchString(e.Name()) {
			matches = append(matches, e.Name())
		}
	}
	if len(matches) == 0 {
		return "", errors.New("当前目录未找到 世诚澳洲价格表*.xlsx 文件")
	}
	sort.Strings(matches)
	return matches[0], nil
}

// ====================== xlsx 读取 ======================

// 通用 zip 读取：返回指定 entry 的字节内容
func readZipEntry(zr *zip.ReadCloser, name string) ([]byte, error) {
	for _, f := range zr.File {
		if f.Name == name {
			rc, err := f.Open()
			if err != nil {
				return nil, err
			}
			defer rc.Close()
			return io.ReadAll(rc)
		}
	}
	return nil, fmt.Errorf("zip 内找不到 %s", name)
}

type xlWorkbook struct {
	Sheets struct {
		Sheet []struct {
			Name string `xml:"name,attr"`
			RId  string `xml:"id,attr"`
		} `xml:"sheet"`
	} `xml:"sheets"`
}

type xlRels struct {
	Relationships []struct {
		Id     string `xml:"Id,attr"`
		Target string `xml:"Target,attr"`
	} `xml:"Relationship"`
}

type xlSharedStrings struct {
	SI []struct {
		T  string `xml:"t"`
		Rs []struct {
			T string `xml:"t"`
		} `xml:"r"`
	} `xml:"si"`
}

// sheet xml 结构（只解析需要的部分）
type xlRow struct {
	R    string  `xml:"r,attr"`
	Cells []xlCell `xml:"c"`
}

type xlCell struct {
	Ref  string `xml:"r,attr"`
	Type string `xml:"t,attr"`
	V    string `xml:"v"`
	F    string `xml:"f"`
	IS   *struct {
		T string `xml:"t"`
	} `xml:"is"`
}

type xlSheetData struct {
	Rows []xlRow `xml:"row"`
}

type xlWorksheet struct {
	SheetData xlSheetData `xml:"sheetData"`
}

// 单元格的解析结果
type cellVal struct {
	str string
	num float64
	ok  bool
}

// 把 "A12" 转成列字母 + 行号
func splitRef(ref string) (col string, row int) {
	for i, r := range ref {
		if r >= '0' && r <= '9' {
			row, _ = strconv.Atoi(ref[i:])
			col = ref[:i]
			return
		}
	}
	return "", 0
}

func loadSC01(path string) (*SC01Data, error) {
	zr, err := zip.OpenReader(path)
	if err != nil {
		return nil, fmt.Errorf("打开 xlsx 失败: %w", err)
	}
	defer zr.Close()

	// 1) workbook.xml
	wbBytes, err := readZipEntry(zr, "xl/workbook.xml")
	if err != nil {
		return nil, err
	}
	var wb xlWorkbook
	if err := xml.Unmarshal(wbBytes, &wb); err != nil {
		return nil, fmt.Errorf("解析 workbook.xml: %w", err)
	}
	var sc01RId string
	for _, s := range wb.Sheets.Sheet {
		if s.Name == "SC01" {
			sc01RId = s.RId
			break
		}
	}
	if sc01RId == "" {
		return nil, errors.New("workbook.xml 中未找到 SC01 表")
	}

	// 2) workbook.xml.rels
	relBytes, err := readZipEntry(zr, "xl/_rels/workbook.xml.rels")
	if err != nil {
		return nil, err
	}
	var rels xlRels
	if err := xml.Unmarshal(relBytes, &rels); err != nil {
		return nil, fmt.Errorf("解析 workbook.xml.rels: %w", err)
	}
	var sheetPath string
	for _, r := range rels.Relationships {
		if r.Id == sc01RId {
			// Target 是相对 xl/ 的，例如 "worksheets/sheet6.xml"
			t := strings.TrimPrefix(r.Target, "/")
			if strings.HasPrefix(t, "xl/") {
				sheetPath = t
			} else {
				sheetPath = "xl/" + t
			}
			break
		}
	}
	if sheetPath == "" {
		return nil, errors.New("workbook.xml.rels 中未找到 SC01 对应关系")
	}

	// 3) sharedStrings.xml
	shared := []string{}
	if sstBytes, err := readZipEntry(zr, "xl/sharedStrings.xml"); err == nil {
		var sst xlSharedStrings
		if err := xml.Unmarshal(sstBytes, &sst); err == nil {
			for _, si := range sst.SI {
				if si.T != "" && len(si.Rs) == 0 {
					shared = append(shared, si.T)
				} else if len(si.Rs) > 0 {
					var sb strings.Builder
					sb.WriteString(si.T)
					for _, r := range si.Rs {
						sb.WriteString(r.T)
					}
					shared = append(shared, sb.String())
				}
			}
		}
	}

	// 4) 解析 sheet
	sheetBytes, err := readZipEntry(zr, sheetPath)
	if err != nil {
		return nil, err
	}
	var ws xlWorksheet
	if err := xml.Unmarshal(sheetBytes, &ws); err != nil {
		return nil, fmt.Errorf("解析 %s: %w", sheetPath, err)
	}

	// 5) 构造成 行号 -> {列字母: 值}
	rows := make(map[int]map[string]cellVal)
	for _, r := range ws.SheetData.Rows {
		rowNum, _ := strconv.Atoi(r.R)
		m := make(map[string]cellVal)
		for _, c := range r.Cells {
			col, _ := splitRef(c.Ref)
			if c.Type == "s" && c.V != "" {
				idx, err := strconv.Atoi(c.V)
				if err == nil && idx >= 0 && idx < len(shared) {
					m[col] = cellVal{str: shared[idx], ok: true}
				}
			} else if c.Type == "inlineStr" && c.IS != nil {
				m[col] = cellVal{str: c.IS.T, ok: true}
			} else if c.V != "" {
				// 数字或缓存的字符串
				if f, err := strconv.ParseFloat(c.V, 64); err == nil {
					m[col] = cellVal{num: f, ok: true, str: c.V}
				} else {
					m[col] = cellVal{str: c.V, ok: true}
				}
			}
		}
		rows[rowNum] = m
	}

	// 6) 扫描状态机
	get := func(r int, c string) string {
		if m, ok := rows[r]; ok {
			if v, ok := m[c]; ok {
				return v.str
			}
		}
		return ""
	}
	getF := func(r int, c string) (float64, bool) {
		if m, ok := rows[r]; ok {
			if v, ok := m[c]; ok && v.ok {
				return v.num, true
			}
		}
		return 0, false
	}

	// 仓库 B 列：按 "/" 切分，清理 "..." / 空
	codeRe := regexp.MustCompile(`[^\s\.]+`)
	// 私人 B 列：邮编[1000-2999]
	postRe := regexp.MustCompile(`^邮编\[(\d+)-(\d+)\]$`)

	var dests []Destination
	mode := 0 // 0=未开始, 1=海外仓, 2=私人
	for r := 1; r <= 100; r++ {
		a := strings.TrimSpace(get(r, "A"))
		if a == "" {
			continue
		}
		if a == "FBA与海外仓" {
			mode = 1
			continue
		}
		if a == "私人地址" {
			mode = 2
			continue
		}
		// 跳过表头/标题
		if a == "目的地" || a == "澳大利亚空派大陆飞DDU(SC01)" {
			continue
		}
		if mode == 0 {
			continue
		}
		// 6 档价格
		tiers := make([]float64, 0, 6)
		okAll := true
		for _, col := range []string{"D", "E", "F", "G", "H", "I"} {
			v, ok := getF(r, col)
			if !ok {
				okAll = false
				break
			}
			tiers = append(tiers, v)
		}
		if !okAll || len(tiers) != 6 {
			continue
		}
		lead := strings.TrimSpace(get(r, "J"))
		b := get(r, "B")
		if mode == 1 {
			raw := strings.Split(b, "/")
			var codes []string
			for _, s := range raw {
				s = strings.TrimSpace(s)
				if s == "" || s == "..." || s == "…" {
					continue
				}
				// 保留 codeRe 匹配（剔除可能的多余描述）
				m := codeRe.FindString(s)
				if m != "" {
					codes = append(codes, m)
				}
			}
			dests = append(dests, Destination{
				Kind:       KindWarehouse,
				Name:       a,
				Codes:      codes,
				TierPrices: tiers,
				TierThresh: []float64{22, 50, 100, 300, 500, 1000},
				LeadTime:   lead,
			})
		} else if mode == 2 {
			m := postRe.FindStringSubmatch(strings.TrimSpace(b))
			if m == nil {
				// 邮编格式无法解析，跳过
				continue
			}
			lo, _ := strconv.Atoi(m[1])
			hi, _ := strconv.Atoi(m[2])
			dests = append(dests, Destination{
				Kind:       KindPrivate,
				Name:       a,
				PostMin:    lo,
				PostMax:    hi,
				TierPrices: tiers,
				TierThresh: []float64{22, 50, 100, 300, 500, 1000},
				LeadTime:   lead,
			})
		}
	}

	if len(dests) == 0 {
		return nil, errors.New("SC01 表未解析到任何目的地行")
	}

	// 7) 解析附加费（偏远 / 超重 / 超长 / 卡车服务）
	sch := parseSurcharges(get, getF)

	return &SC01Data{Destinations: dests, Surcharges: sch}, nil
}

// ====================== 附加费解析 ======================

// 从 "100/件" / "500/票" / "350CNY/票" 等中提取数字
func parsePriceCell(s string) float64 {
	re := regexp.MustCompile(`(\d+(?:\.\d+)?)`)
	m := re.FindString(s)
	if m == "" {
		return 0
	}
	v, _ := strconv.ParseFloat(m, 64)
	return v
}

// 解析邮编列表（逗号分隔），过滤空 / 不可解析
func parsePostcodeList(s string) []int {
	parts := strings.Split(s, ",")
	out := make([]int, 0, len(parts))
	for _, p := range parts {
		p = strings.TrimSpace(p)
		if p == "" {
			continue
		}
		n, err := strconv.Atoi(p)
		if err != nil {
			continue
		}
		out = append(out, n)
	}
	sort.Ints(out)
	return out
}

func parseSurcharges(get func(int, string) string, getF func(int, string) (float64, bool)) Surcharges {
	var sch Surcharges

	// 偏远附加费：B20="5/KG", C20=邮编;  B25="10/KG", C25=邮编
	b20 := strings.TrimSpace(get(20, "B"))
	c20 := get(20, "C")
	if b20 != "" && c20 != "" {
		per := parsePriceCell(b20) // 5
		if per > 0 {
			sch.Remote = append(sch.Remote, RemoteTier{
				PerKG:     per,
				Postcodes: parsePostcodeList(c20),
			})
		}
	}
	b25 := strings.TrimSpace(get(25, "B"))
	c25 := get(25, "C")
	if b25 != "" && c25 != "" {
		per := parsePriceCell(b25) // 10
		if per > 0 {
			sch.Remote = append(sch.Remote, RemoteTier{
				PerKG:     per,
				Postcodes: parsePostcodeList(c25),
			})
		}
	}

	// 超重段：行 29-31,  B=计费重≥XKG, C=X/件
	for _, r := range []int{29, 30, 31} {
		b := strings.TrimSpace(get(r, "B"))
		c := get(r, "C")
		if b == "" || c == "" {
			continue
		}
		re := regexp.MustCompile(`计费重[≥>=]+(\d+)\s*KG`)
		m := re.FindStringSubmatch(b)
		if m == nil {
			continue
		}
		min, _ := strconv.ParseFloat(m[1], 64)
		fee := parsePriceCell(c)
		if min > 0 && fee > 0 {
			sch.OverweightTiers = append(sch.OverweightTiers, OverweightTier{
				MinBillable: min, Fee: fee,
			})
		}
	}

	// 超长段：行 32-37,  B=单边超长≥A-BCM 或 ≥XCM, C=X/件
	for _, r := range []int{32, 33, 34, 35, 36, 37} {
		b := strings.TrimSpace(get(r, "B"))
		c := get(r, "C")
		if b == "" || c == "" {
			continue
		}
		var minS, maxS float64
		if re := regexp.MustCompile(`单边超长[≥>=]+(\d+)\s*-\s*(\d+)\s*CM`); re.MatchString(b) {
			m := re.FindStringSubmatch(b)
			minS, _ = strconv.ParseFloat(m[1], 64)
			maxS, _ = strconv.ParseFloat(m[2], 64)
		} else if re := regexp.MustCompile(`单边超长[≥>=]+(\d+)\s*CM`); re.MatchString(b) {
			m := re.FindStringSubmatch(b)
			minS, _ = strconv.ParseFloat(m[1], 64)
			maxS = math.Inf(1)
		} else {
			continue
		}
		fee := parsePriceCell(c)
		if fee > 0 {
			sch.OversizeTiers = append(sch.OversizeTiers, OversizeTier{
				MinSide: minS, MaxSide: maxS, Fee: fee,
			})
		}
	}

	// 尾板车服务：行 38,  B=[可选]计费重≥XKG, C=X/票
	{
		b := strings.TrimSpace(get(38, "B"))
		c := get(38, "C")
		if b != "" && c != "" {
			re := regexp.MustCompile(`计费重[≥>=]+(\d+)\s*KG`)
			m := re.FindStringSubmatch(b)
			if m != nil {
				sch.TailLiftMinBil, _ = strconv.ParseFloat(m[1], 64)
				sch.TailLiftFee = parsePriceCell(c)
			}
		}
	}

	// 重卡卸货服务：行 40,  B=[可选] 计费重≥XKG 并且 单边超长≥YCM, C=X/票
	{
		b := strings.TrimSpace(get(40, "B"))
		c := get(40, "C")
		if b != "" && c != "" {
			re := regexp.MustCompile(`(?s)计费重[≥>=]+(\d+)\s*KG[\s\S]*单边超长[≥>=]+(\d+)\s*CM`)
			m := re.FindStringSubmatch(b)
			if m != nil {
				sch.HeavyMinBil, _ = strconv.ParseFloat(m[1], 64)
				sch.HeavyMinSide, _ = strconv.ParseFloat(m[2], 64)
				sch.HeavyFee = parsePriceCell(c)
			}
		}
	}

	// 重卡必选条件：行 42 (≥1200KG), 行 43 (≥800KG 且 ≥240CM)
	for _, r := range []int{42, 43} {
		b := strings.TrimSpace(get(r, "B"))
		if b == "" {
			continue
		}
		var minB, minS float64
		var desc string
		if re := regexp.MustCompile(`(?s)计费重[≥>=]+(\d+)\s*KG[\s\S]*单边超长[≥>=]+(\d+)\s*CM`); re.MatchString(b) {
			m := re.FindStringSubmatch(b)
			minB, _ = strconv.ParseFloat(m[1], 64)
			minS, _ = strconv.ParseFloat(m[2], 64)
			desc = "计费重≥" + m[1] + "KG 且 单边超长≥" + m[2] + "CM"
		} else if re := regexp.MustCompile(`计费重[≥>=]+(\d+)\s*KG`); re.MatchString(b) {
			m := re.FindStringSubmatch(b)
			minB, _ = strconv.ParseFloat(m[1], 64)
			minS = 0
			desc = "计费重≥" + m[1] + "KG"
		} else {
			continue
		}
		sch.HeavyRequireds = append(sch.HeavyRequireds, HeavyRequired{
			MinBillable: minB, MinSide: minS, Desc: desc,
		})
	}

	return sch
}

// ====================== 附加费计算 ======================

// 超重附加（可叠加）
func calcOverweight(billable float64, tiers []OverweightTier) (float64, []OverweightTier) {
	var total float64
	var hit []OverweightTier
	for _, t := range tiers {
		if billable >= t.MinBillable {
			total += t.Fee
			hit = append(hit, t)
		}
	}
	return total, hit
}

// 超长附加（单档）
func calcOversize(longestSide float64, tiers []OversizeTier) (float64, *OversizeTier) {
	for i, t := range tiers {
		if longestSide >= t.MinSide && longestSide <= t.MaxSide {
			return t.Fee, &tiers[i]
		}
	}
	return 0, nil
}

// 偏远附加：返回 (per-kg, 是否偏远)
func checkRemote(postcode int, remote []RemoteTier) (float64, bool) {
	for _, tier := range remote {
		for _, p := range tier.Postcodes {
			if p == postcode {
				return tier.PerKG, true
			}
		}
	}
	return 0, false
}

// 是否必选重卡
func heavyRequired(billable, longestSide float64, reqs []HeavyRequired) (bool, string) {
	for _, r := range reqs {
		if billable >= r.MinBillable {
			if r.MinSide == 0 || longestSide >= r.MinSide {
				return true, r.Desc
			}
		}
	}
	return false, ""
}

// 重卡是否可选条件（≥80KG 且 单边≥240CM）
func heavyOptional(billable, longestSide float64, s Surcharges) bool {
	return s.HeavyMinBil > 0 && billable >= s.HeavyMinBil &&
		s.HeavyMinSide > 0 && longestSide >= s.HeavyMinSide
}

// 单边最长 = max(L, W, H)
func longestSide(L, W, H float64) float64 {
	m := L
	if W > m {
		m = W
	}
	if H > m {
		m = H
	}
	return m
}

// ====================== 计算 ======================

func volumeWeight(L, W, H float64) float64 {
	return L * W * H / 6000.0
}

// 匹配价格档：>= 区间下限
// 找到最大的满足 t <= billable 的 t
// 返回 (档下标, 阈值, 单价)
func matchTier(billable float64, thresh, prices []float64) (int, float64, float64) {
	if billable <= 0 {
		return 0, thresh[0], prices[0]
	}
	idx := 0
	for i, t := range thresh {
		if billable >= t {
			idx = i
		} else {
			break
		}
	}
	return idx, thresh[idx], prices[idx]
}

func round2(x float64) float64 {
	return math.Round(x*100) / 100
}

// ====================== CLI ======================

var reader = bufio.NewReader(os.Stdin)

func readLine(prompt string) (string, error) {
	fmt.Print(prompt)
	line, err := reader.ReadString('\n')
	if err != nil {
		if err == io.EOF {
			return strings.TrimRight(line, "\r\n"), io.EOF
		}
		return "", err
	}
	return strings.TrimRight(strings.TrimRight(line, "\n"), "\r"), nil
}

func askFloat(prompt string) (float64, error) {
	for {
		s, err := readLine(prompt)
		if err != nil && err != io.EOF {
			return 0, err
		}
		if strings.TrimSpace(s) == "" {
			continue
		}
		v, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
		if err != nil || v <= 0 {
			fmt.Println("  ✗ 请输入大于 0 的数字")
			continue
		}
		return v, nil
	}
}

func askInt(prompt string, lo, hi int) (int, error) {
	for {
		s, err := readLine(prompt)
		if err != nil && err != io.EOF {
			return 0, err
		}
		s = strings.TrimSpace(s)
		if s == "q" || s == "Q" {
			return 0, io.EOF
		}
		v, err := strconv.Atoi(s)
		if err != nil || v < lo || v > hi {
			fmt.Printf("  ✗ 请输入 %d-%d 之间的编号（输入 q 退出）\n", lo, hi)
			continue
		}
		return v, nil
	}
}

func printMenu(dests []Destination) {
	fmt.Println()
	fmt.Println("===== 目的地大类 =====")
	for i, d := range dests {
		idx := i + 1
		switch d.Kind {
		case KindWarehouse:
			preview := d.Codes
			if len(preview) > 4 {
				preview = preview[:4]
			}
			fmt.Printf("  %2d. [海外仓] %-22s  代码示例: %s\n", idx, d.Name, strings.Join(preview, "/"))
		case KindPrivate:
			fmt.Printf("  %2d. [私人地址] %-18s  邮编区间: [%d-%d]\n", idx, d.Name, d.PostMin, d.PostMax)
		}
	}
}

// y/n 询问。defaultYes=true 默认 y；prompt 末尾可加 "(y/n, 默认 y/n)"
func askYesNo(prompt string, defaultYes bool) (bool, error) {
	hint := "(y/n, 默认 y)"
	if !defaultYes {
		hint = "(y/n, 默认 n)"
	}
	for {
		s, err := readLine(prompt + hint + ": ")
		if err != nil && err != io.EOF {
			return false, err
		}
		s = strings.TrimSpace(strings.ToLower(s))
		if s == "q" || s == "Q" {
			return false, io.EOF
		}
		if s == "" {
			return defaultYes, nil
		}
		if s == "y" || s == "yes" {
			return true, nil
		}
		if s == "n" || s == "no" {
			return false, nil
		}
		fmt.Println("  ✗ 请输入 y 或 n")
	}
}

// 一件货物的重量/尺寸信息
type itemInfo struct {
	Actual   float64
	L, W, H  float64
	Vol      float64
	Billable float64
	Longest  float64
}

// yes/no 询问，必须显式输入（用于"继续添加货物"）
func askContinue(prompt string) (bool, error) {
	for {
		s, err := readLine(prompt + " (yes/no): ")
		if err != nil && err != io.EOF {
			return false, err
		}
		s = strings.TrimSpace(strings.ToLower(s))
		if s == "yes" || s == "y" {
			return true, nil
		}
		if s == "no" || s == "n" {
			return false, nil
		}
		fmt.Println("  ✗ 请输入 yes 或 no")
	}
}

func runOneQuote(data *SC01Data) error {
	dests := data.Destinations
	sch := data.Surcharges

	// 1) 循环输入多件货物的重量 / 尺寸
	var items []itemInfo
	for {
		fmt.Println()
		fmt.Printf("----- 第 %d 件 -----\n", len(items)+1)
		w, err := askFloat("请输入实际重量(KG): ")
		if err != nil {
			return err
		}
		dimLine, err := readLine("请输入尺寸(cm)，长 宽 高（空格分隔）: ")
		if err != nil && err != io.EOF {
			return err
		}
		parts := strings.Fields(strimCJKSpace(dimLine))
		if len(parts) != 3 {
			fmt.Println("  ✗ 需输入 3 个数字（长 宽 高）")
			continue
		}
		L, err1 := strconv.ParseFloat(parts[0], 64)
		W, err2 := strconv.ParseFloat(parts[1], 64)
		H, err3 := strconv.ParseFloat(parts[2], 64)
		if err1 != nil || err2 != nil || err3 != nil || L <= 0 || W <= 0 || H <= 0 {
			fmt.Println("  ✗ 长宽高必须是大于 0 的数字")
			continue
		}
		vw := volumeWeight(L, W, H)
		billable := math.Max(w, vw)
		longest := longestSide(L, W, H)
		items = append(items, itemInfo{Actual: w, L: L, W: W, H: H, Vol: vw, Billable: billable, Longest: longest})
		fmt.Printf("  本件: 实重 %.2f KG / 体积重 %.2f KG / 计费重 %.2f KG / 单边最长 %.2f CM\n",
			w, vw, billable, longest)

		cont, err := askContinue("继续添加货物?")
		if err != nil {
			return err
		}
		if !cont {
			break
		}
	}

	if len(items) == 0 {
		fmt.Println("  ✗ 至少需要输入一件货物")
		return nil
	}

	// 累加总计费重 / 总单边最长
	var totalBillable, totalLongest float64
	for _, it := range items {
		totalBillable += it.Billable
		if it.Longest > totalLongest {
			totalLongest = it.Longest
		}
	}

	// 2) 显示件数明细
	fmt.Println()
	fmt.Println("----- 件数明细 -----")
	for i, it := range items {
		fmt.Printf("  第 %d 件  实重 %.2f KG  尺寸 %.0fx%.0fx%.0f CM  体积重 %.2f KG  计费重 %.2f KG\n",
			i+1, it.Actual, it.L, it.W, it.H, it.Vol, it.Billable)
	}
	fmt.Println("  --------------------------------")
	fmt.Printf("  总件数: %d  总计费重: %.2f KG  单边最长: %.2f CM\n",
		len(items), totalBillable, totalLongest)

	// 3) 选目的地
	printMenu(dests)
	choice, err := askInt("请选择目的地大类左侧的数字编号: ", 1, len(dests))
	if err != nil {
		return err
	}
	dest := dests[choice-1]

	// 4) 输入代码 / 邮编
	var match string
	switch dest.Kind {
	case KindWarehouse:
		for {
			s, err := readLine(fmt.Sprintf("请输入仓库代码 (例: %s): ", firstOrEmpty(dest.Codes)))
			if err != nil && err != io.EOF {
				return err
			}
			if s == "q" || s == "Q" {
				return io.EOF
			}
			s = strings.TrimSpace(s)
			if s == "" {
				continue
			}
			up := strings.ToUpper(s)
			hit := false
			for _, c := range dest.Codes {
				if strings.ToUpper(c) == up {
					match = c
					hit = true
					break
				}
			}
			if hit {
				break
			}
			// 提示示例
			preview := dest.Codes
			if len(preview) > 6 {
				preview = preview[:6]
			}
			fmt.Printf("  ✗ 未找到代码 %q，本行示例: %s\n", s, strings.Join(preview, "/"))
		}
	case KindPrivate:
		for {
			s, err := readLine(fmt.Sprintf("请输入邮编 (区间 %d-%d): ", dest.PostMin, dest.PostMax))
			if err != nil && err != io.EOF {
				return err
			}
			if s == "q" || s == "Q" {
				return io.EOF
			}
			s = strings.TrimSpace(s)
			p, err := strconv.Atoi(s)
			if err != nil || p < dest.PostMin || p > dest.PostMax {
				fmt.Printf("  ✗ 邮编需在 %d-%d 之间\n", dest.PostMin, dest.PostMax)
				continue
			}
			match = s
			break
		}
	}

	// 4.5) 申报金额 + 税金（DUTY / GST / 政府固定费 / COO 产地证）
	fmt.Println()
	fmt.Println("----- 税金信息 -----")
	declared, err := askFloat("请输入申报金额(AUD): ")
	if err != nil {
		return err
	}
	cooOn, err := askYesNo("是否办理 COO 产地证 (150 CNY)? ", false)
	if err != nil {
		return err
	}
	const cooFeeAmt = 150.0
	var (
		cooFee  float64 // CNY
		dutyFee float64 // AUD
		gstFee  float64 // AUD
		govFee  float64 // AUD
	)
	if cooOn {
		cooFee = cooFeeAmt
	} else {
		dutyFee = declared * 0.05
	}
	gstFee = declared * 0.10
	if declared <= 10000 {
		govFee = 118
	} else {
		govFee = 220
	}

	// 5) 匹配价格档（基于总计费重）
	ti, thr, price := matchTier(totalBillable, dest.TierThresh, dest.TierPrices)
	baseTotal := totalBillable * price

	// 6) 私人地址额外计费
	var (
		overweightFee float64
		overweightHit []OverweightTier
		oversizeFee   float64
		oversizeHit   *OversizeTier
		remotePerKG   float64
		remoteFee     float64
		remoteHit     bool
		tailLiftOn    bool
		tailLiftFee   float64
		heavyOn       bool
		heavyFee      float64
		heavyReason   string
		heavyForced   bool
	)
	if dest.Kind == KindPrivate {
		// 6.1 超重
		overweightFee, overweightHit = calcOverweight(totalBillable, sch.OverweightTiers)
		// 6.2 超长
		oversizeFee, oversizeHit = calcOversize(totalLongest, sch.OversizeTiers)
		// 6.3 偏远
		postcode, _ := strconv.Atoi(match)
		remotePerKG, remoteHit = checkRemote(postcode, sch.Remote)
		if remoteHit {
			remoteFee = remotePerKG * totalBillable
		}
		// 6.4 卸货服务（基于总计费重）
		const (
			tailLiftFeeAmt   = 500.0
			heavyUnloadFee   = 2500.0
			tailLiftMinTotal = 30.0
			heavyMustTotal   = 1200.0
		)
		if totalBillable >= heavyMustTotal {
			// 总计费重 ≥ 1200KG：必须重卡卸货
			heavyForced = true
			heavyReason = "总计费重≥1200KG"
			heavyOn = true
			heavyFee = heavyUnloadFee
		} else if totalBillable >= tailLiftMinTotal {
			// 总计费重 ≥ 30KG：尾板车 / 重卡 / 不需要
			fmt.Println()
			fmt.Println("  ----- 卸货服务选择 -----")
			fmt.Printf("  1. 尾板车服务    (%g CNY)\n", tailLiftFeeAmt)
			fmt.Printf("  2. 重卡卸货服务  (%g CNY)\n", heavyUnloadFee)
			fmt.Println("  3. 不需要")
			ch, err := askInt("请选择 (1-3): ", 1, 3)
			if err != nil {
				return err
			}
			switch ch {
			case 1:
				tailLiftOn = true
				tailLiftFee = tailLiftFeeAmt
			case 2:
				heavyOn = true
				heavyFee = heavyUnloadFee
				heavyReason = "总计费重≥30KG（可选）"
			case 3:
				// 不需要
			}
		}
	}

	// 7) 总计
	extraTotal := overweightFee + oversizeFee + remoteFee + tailLiftFee + heavyFee
	const customsFee = 350.0
	cnySubtotal := baseTotal + extraTotal + customsFee + cooFee
	audSubtotal := dutyFee + gstFee + govFee

	// 8) 输出
	fmt.Println()
	fmt.Println("========== 报价结果 ==========")
	fmt.Printf("  目的地        : %s [%s]\n", dest.Name, dest.Kind)
	if dest.Kind == KindWarehouse {
		fmt.Printf("  命中仓库代码  : %s\n", match)
	} else {
		fmt.Printf("  命中邮编      : %s\n", match)
	}
	fmt.Printf("  总件数        : %d\n", len(items))
	fmt.Printf("  总计费重(KG)  : %.2f\n", totalBillable)
	fmt.Printf("  单边最长(CM)  : %.2f\n", totalLongest)
	fmt.Printf("  价格档        : %.0fKG 档 (第 %d 档)\n", thr, ti+1)
	fmt.Printf("  单价(CNY/KG)  : %.2f\n", price)
	if dest.LeadTime != "" {
		fmt.Printf("  预计时效      : %s\n", dest.LeadTime)
	}
	fmt.Println("  --------------------------------")
	fmt.Printf("  基础运费      : %.2f\n", round2(baseTotal))
	if dest.Kind == KindPrivate {
		if overweightFee > 0 {
			var ovParts []string
			for _, t := range overweightHit {
				ovParts = append(ovParts, fmt.Sprintf("≥%.0fKG=%v", t.MinBillable, t.Fee))
			}
			fmt.Printf("  超重附加      : %.2f  (%s)\n", round2(overweightFee), strings.Join(ovParts, " + "))
		} else {
			fmt.Println("  超重附加      : 0.00")
		}
		if oversizeFee > 0 && oversizeHit != nil {
			if math.IsInf(oversizeHit.MaxSide, 1) {
				fmt.Printf("  超长附加      : %.2f  (≥%.0fCM)\n", round2(oversizeFee), oversizeHit.MinSide)
			} else {
				fmt.Printf("  超长附加      : %.2f  (%.0f-%.0fCM)\n", round2(oversizeFee), oversizeHit.MinSide, oversizeHit.MaxSide)
			}
		} else {
			fmt.Println("  超长附加      : 0.00")
		}
		if remoteHit {
			fmt.Printf("  偏远附加      : %.2f  (%v CNY/KG × %.2f KG)\n", round2(remoteFee), remotePerKG, totalBillable)
		} else {
			fmt.Println("  偏远附加      : 0.00  (非偏远邮编)")
		}
		if tailLiftOn {
			fmt.Printf("  尾板车服务    : %.2f\n", round2(tailLiftFee))
		}
		if heavyOn {
			tag := "【可选: " + heavyReason + "】"
			if heavyForced {
				tag = "【必选: " + heavyReason + "】"
			}
			fmt.Printf("  重卡卸货服务  : %.2f  %s\n", round2(heavyFee), tag)
		}
		fmt.Println("  --------------------------------")
		fmt.Printf("  小计附加      : %.2f\n", round2(extraTotal))
	}
	fmt.Printf("  运费小计(CNY) : %.2f\n", round2(baseTotal+extraTotal))
	fmt.Printf("  一般报关费    : %.2f CNY\n", round2(customsFee))
	if cooOn {
		fmt.Printf("  COO 产地证    : %.2f CNY  【已办理，DUTY 减免】\n", round2(cooFee))
	} else {
		fmt.Printf("  DUTY 关税     : %.2f AUD  (申报金额 %.2f × 5%%)\n", round2(dutyFee), declared)
	}
	fmt.Printf("  GST 消费税    : %.2f AUD  (申报金额 × 10%%)\n", round2(gstFee))
	if declared <= 10000 {
		fmt.Printf("  政府固定费    : 118.00 AUD  (申报金额 ≤ 10000)\n")
	} else {
		fmt.Printf("  政府固定费    : 220.00 AUD  (申报金额 > 10000)\n")
	}
	fmt.Println("================================")
	fmt.Printf("  总价          : %.2f CNY + %.2f AUD\n", round2(cnySubtotal), round2(audSubtotal))
	fmt.Println("================================")
	return nil
}

// 去除字符串中可能存在的全角空格
func strimCJKSpace(s string) string {
	r := strings.NewReplacer(
		"\u3000", " ",
		"，", " ",
		"，", " ",
		"，", " ",
	)
	return r.Replace(s)
}

func firstOrEmpty(s []string) string {
	if len(s) == 0 {
		return ""
	}
	return s[0]
}

func main() {
	fmt.Println("===== SC01 运费计算器 (澳大利亚空派大陆飞DDU) =====")
	path, err := findXLSX()
	if err != nil {
		fmt.Println("✗", err)
		os.Exit(1)
	}
	fmt.Printf("  加载价格表   : %s\n", path)

	data, err := loadSC01(path)
	if err != nil {
		fmt.Println("✗", err)
		os.Exit(1)
	}
	fmt.Printf("  已解析目的地 : %d 条\n", len(data.Destinations))
	fmt.Printf("  偏远邮编     : %d 档 (5/KG: %d 个; 10/KG: %d 个)\n",
		len(data.Surcharges.Remote),
		len(data.Surcharges.Remote[0].Postcodes),
		lenOfSecond(data.Surcharges.Remote))

	for {
		fmt.Println()
		err := runOneQuote(data)
		if err == io.EOF {
			fmt.Println("已退出。")
			return
		}
		if err != nil {
			fmt.Println("✗", err)
			return
		}
		yn, _ := readLine("\n继续报价? (y/n，默认 y): ")
		yn = strings.TrimSpace(strings.ToLower(yn))
		if yn == "n" || yn == "no" {
			fmt.Println("已退出。")
			return
		}
	}
}

func lenOfSecond(rt []RemoteTier) int {
	if len(rt) < 2 {
		return 0
	}
	return len(rt[1].Postcodes)
}

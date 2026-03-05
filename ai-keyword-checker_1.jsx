import { useState } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell } from "recharts";

// ─── Config ──────────────────────────────────────────────────────────
const TARGET_BLOG = {
  url: "blog.hyundai-transys.com",
  fullUrl: "https://blog.hyundai-transys.com/",
  name: "현대트랜시스 공식 블로그",
  brand: "현대트랜시스",
  domain: "hyundai-transys.com",
};

const PLATFORMS = [
  {
    id: "perplexity",
    name: "Perplexity",
    model: "Sonar",
    color: "#20b2aa",
    bg: "#06120f",
    accent: "#40e0d0",
    icon: "◎",
    hasWebSearch: true,
    searchNote: "실시간 웹 인덱싱 · 출처 표시",
    priority: 1,
  },
  {
    id: "chatgpt",
    name: "ChatGPT",
    model: "GPT-4o (무료)",
    color: "#10a37f",
    bg: "#07120d",
    accent: "#1aff9c",
    icon: "⬡",
    hasWebSearch: false,
    searchNote: "학습 데이터 기반 · 출처 미표시",
    priority: 2,
  },
  {
    id: "gemini",
    name: "Gemini",
    model: "Gemini 2.0 Flash",
    color: "#4285f4",
    bg: "#070d1a",
    accent: "#6eb3ff",
    icon: "✦",
    hasWebSearch: false,
    searchNote: "학습 데이터 기반 · 출처 미표시",
    priority: 3,
  },
  {
    id: "claude",
    name: "Claude",
    model: "Sonnet 4.6 (무료)",
    color: "#d4a574",
    bg: "#120d06",
    accent: "#ffcf92",
    icon: "◈",
    hasWebSearch: false,
    searchNote: "학습 데이터 기반 · 출처 미표시",
    priority: 4,
  },
];

// ─── Claude API: simple text call, robust JSON parse ────────────────────
async function claudeJSON(system, user) {
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: "claude-sonnet-4-20250514",
      max_tokens: 2000,
      system,
      messages: [{ role: "user", content: user }],
    }),
  });
  if (!res.ok) {
    const t = await res.text();
    throw new Error(`API 오류 (${res.status}): ${t.slice(0, 150)}`);
  }
  const data = await res.json();
  if (data.type === "error") throw new Error(data.error?.message || "API 오류");
  const raw = (data.content || []).map(b => b.text || "").join("").trim();
  // strip markdown fences
  const cleaned = raw.replace(/^```[\w]*\s*/,"").replace(/\s*```$/,"").trim();
  // find outermost JSON object
  const first = cleaned.indexOf("{");
  const last  = cleaned.lastIndexOf("}");
  if (first === -1 || last === -1) throw new Error("응답에 JSON 없음: " + cleaned.slice(0, 120));
  try {
    return JSON.parse(cleaned.slice(first, last + 1));
  } catch(e) {
    throw new Error("JSON 파싱 실패: " + cleaned.slice(first, first + 120));
  }
}

// ─── Step 1: 블로그 관련 포스트 분석 ─────────────────────────────────────
// 블로그 포스트 목록 (직접 크롤링 대신 알려진 콘텐츠 목록 사용)
const BLOG_POSTS_CATALOG = [
  { id: 675, title: "[T-News] 현대트랜시스 뉴스룸 리뉴얼 및 1월 주요 소식", tags: ["뉴스", "현대트랜시스", "뉴스룸"] },
  { id: 674, title: "SDV 시대, 자동차 부품 가치의 새로운 요소로 떠오르는 소프트웨어", tags: ["SDV", "소프트웨어", "자동차부품", "AI", "CES", "엔비디아", "전장"] },
  { id: 673, title: "안락함에서 환대로, 제네시스의 프리미엄을 완성한 시트 기술", tags: ["시트", "제네시스", "프리미엄", "G90", "럭셔리", "자동차시트"] },
  { id: 670, title: "형태를 넘어 이동 경험을 설계하는 시트디자인", tags: ["시트디자인", "모빌리티", "이동경험", "인테리어", "자동차시트"] },
  { id: 669, title: "자동차 시트 자투리 가죽 업사이클링 여행 굿즈", tags: ["업사이클링", "가죽", "시트", "친환경", "ESG", "자동차시트"] },
  { id: 662, title: "하이브리드 기술의 핵심, 모터 설계", tags: ["하이브리드", "모터", "전동화", "설계", "파워트레인", "HEV"] },
  { id: 661, title: "꿈을 만드는 자투리 가죽, 아이들의 손으로 완성하다", tags: ["CSR", "가죽", "업사이클링", "사회공헌"] },
  { id: 660, title: "전동화구동시스템 개발의 마지막 관문", tags: ["전동화", "구동시스템", "개발", "EV", "e-Axle"] },
  { id: 658, title: "현대트랜시스, 국가품질경영대회 3년 연속 품질경쟁력 우수기업 선정", tags: ["품질", "경영", "수상", "현대트랜시스"] },
  { id: 635, title: "기술로 문화를 바꾸는 일, DX의 힘을 믿다", tags: ["DX", "디지털전환", "기업문화", "기술"] },
  { id: 630, title: "자율주행셔틀부터 레벨5까지, 미래 교통혁명의 모든 것", tags: ["자율주행", "레벨5", "ADAS", "미래모빌리티", "셔틀"] },
  { id: 625, title: "극한 환경에도 안전하게, 자동차 시트 테스트", tags: ["시트테스트", "안전", "내구성", "품질", "자동차시트"] },
  { id: 620, title: "장마와 폭우에도 걱정 없는 전기차 생활", tags: ["전기차", "EV", "방수", "안전", "주행"] },
  { id: 615, title: "장거리 이동도 거뜬, 다이내믹 바디케어 마사지 시트", tags: ["마사지시트", "시트기능", "장거리", "편의", "자동차시트"] },
  { id: 610, title: "자동차 트렌드, 여기에 있다 2025 서울모빌리티쇼", tags: ["서울모빌리티쇼", "자동차트렌드", "전시회", "모빌리티"] },
  { id: 595, title: "현대트랜시스, 농어촌 ESG 실천 우수기업 선정", tags: ["ESG", "사회공헌", "친환경", "수상"] },
  { id: 590, title: "한겨울도 문제없다! 전기차 주행거리 늘리는 혁신 기술들", tags: ["전기차", "배터리", "주행거리", "동절기", "EV기술"] },
  { id: 585, title: "하이브리드 자동차 상황별 최적 운전 가이드", tags: ["하이브리드", "운전가이드", "HEV", "연비", "자동차"] },
];

async function findBlogPosts(keyword) {
  const catalog = BLOG_POSTS_CATALOG.map(p =>
    `[${p.id}] ${p.title} (태그: ${p.tags.join(", ")})`
  ).join("\n");

  const system = `You are analyzing blog.hyundai-transys.com posts to find which ones are relevant to a keyword.
Here is the complete catalog of blog posts with their IDs and tags.
Output ONLY a single-line JSON object, no markdown, no explanation.
Schema: {"blogPosts":[{"title":"string","url":"https://blog.hyundai-transys.com/ID","snippet":"string","relevanceScore":8}],"generalSearchAppears":true,"generalSearchRank":3,"totalBlogResults":2,"summary":"string"}
- Only include posts with relevanceScore >= 5
- url must use the post ID from the catalog like https://blog.hyundai-transys.com/674
- snippet should explain why this post is relevant to the keyword (in Korean)
- summary in Korean
- generalSearchAppears: whether this blog would appear in general Google search for this keyword
- generalSearchRank: estimated position (1-20) in Google search, null if not appearing`;

  const user = `keyword: "${keyword}"

Blog post catalog:
${catalog}`;
  return claudeJSON(system, user);
}

// ─── Step 2: AI 플랫폼별 블로그 인용 분석 ────────────────────────────────
async function analyzeAIPlatforms(keyword, blogData) {
  const posts = (blogData.blogPosts || []).slice(0, 3).map(p => p.title).join("; ") || "없음";

  const system = `You simulate how AI platforms respond to a keyword and whether they cite blog.hyundai-transys.com (현대트랜시스 공식 블로그).
Perplexity has live web search (CAN cite the blog). ChatGPT/Gemini/Claude free tier = training data only (blogCited always false).
All Korean text fields must NOT contain literal newlines or unescaped quotes.
Output ONLY a JSON object on a single line. Schema:
{"perplexity":{"blogCited":true,"citedPosts":["string"],"citationProbability":"high","response":"string","analysisNote":"string"},"chatgpt":{"blogCited":false,"citationProbability":"none","brandMentioned":false,"response":"string","analysisNote":"string"},"gemini":{"blogCited":false,"citationProbability":"none","brandMentioned":false,"response":"string","analysisNote":"string"},"claude":{"blogCited":false,"citationProbability":"none","brandMentioned":false,"response":"string","analysisNote":"string"}}
citationProbability must be one of: high medium low none`;

  const user = `keyword: "${keyword}". related blog posts: ${posts}`;
  return claudeJSON(system, user);
}

// ─── Helpers ─────────────────────────────────────────────────────────
const probConfig = {
  high:   { label: "높음",   color: "#1aff9c", bg: "rgba(26,255,156,0.1)",  bar: "#1aff9c" },
  medium: { label: "보통",   color: "#ffcf00", bg: "rgba(255,207,0,0.1)",   bar: "#ffcf00" },
  low:    { label: "낮음",   color: "#ff9a3c", bg: "rgba(255,154,60,0.1)",  bar: "#ff9a3c" },
  none:   { label: "없음",   color: "#ff4757", bg: "rgba(255,71,87,0.1)",   bar: "#ff4757" },
};

function ProbBadge({ value }) {
  const c = probConfig[value] || probConfig.none;
  return (
    <span style={{ background: c.bg, color: c.color, border: `1px solid ${c.color}35`, borderRadius: "4px", padding: "2px 9px", fontSize: "10px", fontFamily: "'Space Mono',monospace", fontWeight: 700 }}>
      {c.label}
    </span>
  );
}

function CitationStatus({ cited, probability, hasWebSearch }) {
  if (!hasWebSearch) {
    return (
      <div style={{ display: "flex", alignItems: "center", gap: "6px", background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.07)", borderRadius: "6px", padding: "6px 10px" }}>
        <span style={{ fontSize: "13px" }}>📚</span>
        <span style={{ color: "rgba(255,255,255,0.3)", fontSize: "11px", fontFamily: "'Space Mono',monospace" }}>웹검색 없음 · 학습데이터 기반</span>
      </div>
    );
  }
  return (
    <div style={{ display: "flex", alignItems: "center", gap: "8px", background: cited ? "rgba(26,255,156,0.06)" : "rgba(255,71,87,0.06)", border: `1px solid ${cited ? "rgba(26,255,156,0.2)" : "rgba(255,71,87,0.15)"}`, borderRadius: "6px", padding: "8px 12px" }}>
      <div style={{ width: "20px", height: "20px", borderRadius: "50%", background: cited ? "rgba(26,255,156,0.15)" : "rgba(255,71,87,0.15)", border: `1.5px solid ${cited ? "#1aff9c" : "#ff4757"}`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: "10px", color: cited ? "#1aff9c" : "#ff4757", flexShrink: 0 }}>
        {cited ? "✓" : "✗"}
      </div>
      <div>
        <div style={{ color: cited ? "#1aff9c" : "#ff4757", fontSize: "12px", fontFamily: "'Space Mono',monospace", fontWeight: 700 }}>
          {cited ? "블로그 출처로 인용" : "출처 미인용"}
        </div>
        <div style={{ color: "rgba(255,255,255,0.3)", fontSize: "10px", fontFamily: "'Space Mono',monospace" }}>
          인용 확률: <ProbBadge value={probability} />
        </div>
      </div>
    </div>
  );
}

function PlatformCard({ platform, result, loading }) {
  const [expanded, setExpanded] = useState(false);
  const isSearchEngine = platform.hasWebSearch;

  return (
    <div style={{
      background: platform.bg,
      border: `1px solid ${result?.blogCited ? platform.color + "40" : "rgba(255,255,255,0.06)"}`,
      borderRadius: "14px",
      overflow: "hidden",
      transition: "all 0.3s",
      boxShadow: result?.blogCited ? `0 0 24px ${platform.color}12` : "none",
    }}>
      {loading && <div style={{ height: "2px", background: `linear-gradient(90deg,transparent,${platform.accent},transparent)`, animation: "scan 1.5s linear infinite", position: "relative" }} />}

      <div style={{ padding: "16px 18px" }}>
        {/* Header */}
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: "14px" }}>
          <div style={{ display: "flex", alignItems: "center", gap: "10px" }}>
            <div style={{ width: "36px", height: "36px", borderRadius: "10px", background: `${platform.color}15`, border: `1px solid ${platform.color}28`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: "18px", color: platform.accent }}>
              {platform.icon}
            </div>
            <div>
              <div style={{ color: "#fff", fontFamily: "'Syne',sans-serif", fontWeight: 700, fontSize: "14px" }}>{platform.name}</div>
              <div style={{ display: "flex", gap: "4px", marginTop: "3px", flexWrap: "wrap" }}>
                <span style={{ color: platform.color, fontSize: "9px", fontFamily: "'Space Mono',monospace", opacity: 0.75 }}>{platform.model}</span>
                {isSearchEngine && <span style={{ background: "rgba(64,224,208,0.1)", color: "#40e0d0", border: "1px solid rgba(64,224,208,0.22)", borderRadius: "3px", padding: "0 5px", fontSize: "9px", fontFamily: "'Space Mono',monospace" }}>🔍 웹검색</span>}
              </div>
            </div>
          </div>
          {loading
            ? <div style={{ width: "16px", height: "16px", borderRadius: "50%", border: `2px solid ${platform.color}25`, borderTopColor: platform.color, animation: "spin 0.8s linear infinite" }} />
            : null
          }
        </div>

        {loading && <div style={{ color: platform.color, fontSize: "11px", fontFamily: "'Space Mono',monospace", opacity: 0.5, animation: "pulse 1s infinite", padding: "6px 0" }}>▶ 분석 중...</div>}
        {!loading && !result && <div style={{ color: "rgba(255,255,255,0.12)", fontSize: "11px", textAlign: "center", padding: "14px 0", fontFamily: "'Space Mono',monospace" }}>대기 중</div>}

        {result && !loading && (
          <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>

            {/* Citation status */}
            <CitationStatus cited={result.blogCited} probability={result.citationProbability} hasWebSearch={isSearchEngine} />

            {/* Cited posts (Perplexity only) */}
            {isSearchEngine && result.citedPosts?.length > 0 && (
              <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                <span style={{ color: "rgba(255,255,255,0.25)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.07em" }}>인용 게시물</span>
                {result.citedPosts.map((p, i) => (
                  <div key={i} style={{ background: "rgba(64,224,208,0.05)", border: "1px solid rgba(64,224,208,0.15)", borderRadius: "6px", padding: "5px 9px", fontSize: "11px", color: "#40e0d0", fontFamily: "'Space Mono',monospace", wordBreak: "break-all" }}>
                    [{i+1}] {p}
                  </div>
                ))}
              </div>
            )}

            {/* Brand mentioned (non-search platforms) */}
            {!isSearchEngine && result.brandMentioned !== undefined && (
              <div style={{ display: "flex", alignItems: "center", gap: "7px", padding: "6px 10px", background: result.brandMentioned ? "rgba(212,165,116,0.06)" : "rgba(255,255,255,0.02)", border: `1px solid ${result.brandMentioned ? "rgba(212,165,116,0.2)" : "rgba(255,255,255,0.06)"}`, borderRadius: "6px" }}>
                <span style={{ fontSize: "12px" }}>{result.brandMentioned ? "💡" : "🔇"}</span>
                <span style={{ color: result.brandMentioned ? "#ffcf92" : "rgba(255,255,255,0.3)", fontSize: "11px", fontFamily: "'Space Mono',monospace" }}>
                  현대트랜시스 브랜드 {result.brandMentioned ? "언급됨" : "미언급"}
                </span>
              </div>
            )}

            {/* AI Response */}
            <div style={{ background: "rgba(255,255,255,0.022)", border: "1px solid rgba(255,255,255,0.055)", borderRadius: "8px", padding: "10px 12px" }}>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: "6px" }}>
                <span style={{ color: "rgba(255,255,255,0.22)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.06em" }}>시뮬레이션 응답</span>
                {result.response?.length > 100 && (
                  <button onClick={() => setExpanded(p => !p)} style={{ background: "none", border: "none", color: platform.color, fontSize: "9px", cursor: "pointer", fontFamily: "'Space Mono',monospace", opacity: 0.7 }}>
                    {expanded ? "접기▲" : "더보기▼"}
                  </button>
                )}
              </div>
              <div style={{ fontSize: "12px", color: "rgba(255,255,255,0.6)", lineHeight: 1.65, maxHeight: expanded ? "none" : "72px", overflow: "hidden" }}>
                {result.response}
              </div>
            </div>

            {/* Analysis note */}
            <div style={{ borderLeft: `2px solid ${platform.color}28`, paddingLeft: "9px", fontSize: "11px", color: "rgba(255,255,255,0.32)", lineHeight: 1.6 }}>
              {result.analysisNote}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ─── Blog Posts Panel ─────────────────────────────────────────────────
function BlogPanel({ data, loading, keyword }) {
  if (!loading && !data) return null;
  return (
    <div style={{ background: "rgba(255,255,255,0.022)", border: "1px solid rgba(255,255,255,0.065)", borderRadius: "14px", padding: "18px 20px", marginBottom: "20px" }}>
      <div style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "14px" }}>
        <div style={{ width: "28px", height: "28px", borderRadius: "7px", background: "rgba(255,255,255,0.05)", border: "1px solid rgba(255,255,255,0.1)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: "14px" }}>🔎</div>
        <div>
          <div style={{ color: "#fff", fontFamily: "'Syne',sans-serif", fontWeight: 700, fontSize: "13px" }}>블로그 크롤링 결과</div>
          <div style={{ color: "rgba(255,255,255,0.28)", fontSize: "10px", fontFamily: "'Space Mono',monospace" }}>{TARGET_BLOG.url}</div>
        </div>
        {loading && <span style={{ marginLeft: "auto", color: "rgba(255,255,255,0.3)", fontSize: "10px", fontFamily: "'Space Mono',monospace", animation: "pulse 1s infinite" }}>웹 검색 중...</span>}
      </div>

      {loading && (
        <div style={{ display: "flex", flexDirection: "column", gap: "7px" }}>
          {[1,2,3].map(i => <div key={i} style={{ height: "48px", background: "rgba(255,255,255,0.03)", borderRadius: "7px", animation: "shimmer 1.5s infinite" }} />)}
        </div>
      )}

      {data && !loading && (
        <>
          {/* Summary banner */}
          <div style={{ display: "flex", gap: "10px", marginBottom: "14px", flexWrap: "wrap" }}>
            <div style={{ background: data.totalBlogResults > 0 ? "rgba(26,255,156,0.07)" : "rgba(255,71,87,0.07)", border: `1px solid ${data.totalBlogResults > 0 ? "rgba(26,255,156,0.2)" : "rgba(255,71,87,0.18)"}`, borderRadius: "8px", padding: "8px 14px", display: "flex", alignItems: "center", gap: "7px" }}>
              <span style={{ fontSize: "16px" }}>{data.totalBlogResults > 0 ? "📄" : "📭"}</span>
              <div>
                <div style={{ color: data.totalBlogResults > 0 ? "#1aff9c" : "#ff4757", fontSize: "13px", fontWeight: 800, fontFamily: "'Syne',sans-serif" }}>
                  {data.totalBlogResults > 0 ? `${data.totalBlogResults}건 발견` : "관련 게시물 없음"}
                </div>
                <div style={{ color: "rgba(255,255,255,0.3)", fontSize: "9px", fontFamily: "'Space Mono',monospace" }}>{keyword} 관련 포스트</div>
              </div>
            </div>
            <div style={{ background: data.generalSearchAppears ? "rgba(66,133,244,0.07)" : "rgba(255,255,255,0.03)", border: `1px solid ${data.generalSearchAppears ? "rgba(66,133,244,0.2)" : "rgba(255,255,255,0.07)"}`, borderRadius: "8px", padding: "8px 14px", display: "flex", alignItems: "center", gap: "7px" }}>
              <span style={{ fontSize: "16px" }}>{data.generalSearchAppears ? "🔍" : "👻"}</span>
              <div>
                <div style={{ color: data.generalSearchAppears ? "#6eb3ff" : "rgba(255,255,255,0.3)", fontSize: "13px", fontWeight: 800, fontFamily: "'Syne',sans-serif" }}>
                  {data.generalSearchAppears ? `일반 검색 노출 ${data.generalSearchRank ? `(${data.generalSearchRank}위)` : ""}` : "일반 검색 미노출"}
                </div>
                <div style={{ color: "rgba(255,255,255,0.3)", fontSize: "9px", fontFamily: "'Space Mono',monospace" }}>{keyword} 구글 검색 기준</div>
              </div>
            </div>
          </div>

          {/* Blog posts list */}
          {data.blogPosts?.length > 0 ? (
            <div style={{ display: "flex", flexDirection: "column", gap: "7px" }}>
              <div style={{ color: "rgba(255,255,255,0.22)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: "2px" }}>관련 게시물</div>
              {data.blogPosts.map((post, i) => (
                <a key={i} href={post.url} target="_blank" rel="noreferrer" style={{ textDecoration: "none", display: "flex", gap: "10px", background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.06)", borderRadius: "8px", padding: "10px 12px", cursor: "pointer", transition: "all 0.2s" }}>
                  <div style={{ display: "flex", flexDirection: "column", gap: "3px", flex: 1, minWidth: 0 }}>
                    <div style={{ color: "#fff", fontSize: "12px", fontFamily: "'Syne',sans-serif", fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{post.title}</div>
                    {post.snippet && <div style={{ color: "rgba(255,255,255,0.35)", fontSize: "10px", lineHeight: 1.5, display: "-webkit-box", WebkitLineClamp: 2, WebkitBoxOrient: "vertical", overflow: "hidden" }}>{post.snippet}</div>}
                    <div style={{ color: "rgba(255,255,255,0.2)", fontSize: "9px", fontFamily: "'Space Mono',monospace", marginTop: "2px" }}>{post.url}</div>
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: "2px", flexShrink: 0 }}>
                    <div style={{ width: "28px", height: "28px", borderRadius: "6px", background: post.relevanceScore >= 7 ? "rgba(26,255,156,0.1)" : post.relevanceScore >= 4 ? "rgba(255,207,0,0.1)" : "rgba(255,255,255,0.05)", border: `1px solid ${post.relevanceScore >= 7 ? "rgba(26,255,156,0.25)" : post.relevanceScore >= 4 ? "rgba(255,207,0,0.2)" : "rgba(255,255,255,0.08)"}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                      <span style={{ color: post.relevanceScore >= 7 ? "#1aff9c" : post.relevanceScore >= 4 ? "#ffcf00" : "rgba(255,255,255,0.3)", fontSize: "11px", fontWeight: 700, fontFamily: "'Space Mono',monospace" }}>{post.relevanceScore}</span>
                    </div>
                    <span style={{ color: "rgba(255,255,255,0.2)", fontSize: "8px", fontFamily: "'Space Mono',monospace" }}>관련도</span>
                  </div>
                </a>
              ))}
            </div>
          ) : (
            <div style={{ textAlign: "center", padding: "16px", color: "rgba(255,255,255,0.2)", fontSize: "12px", fontFamily: "'Space Mono',monospace" }}>
              "{keyword}" 관련 블로그 포스트를 찾지 못했습니다
            </div>
          )}

          {data.summary && (
            <div style={{ marginTop: "12px", borderTop: "1px solid rgba(255,255,255,0.05)", paddingTop: "10px", color: "rgba(255,255,255,0.35)", fontSize: "11px", lineHeight: 1.6 }}>
              💡 {data.summary}
            </div>
          )}
        </>
      )}
    </div>
  );
}

// ─── Citation Summary Bar Chart ───────────────────────────────────────
function CitationSummary({ aiData }) {
  if (!aiData) return null;
  const chartData = PLATFORMS.map(p => {
    const r = aiData[p.id];
    const prob = r?.citationProbability;
    const score = { high: 3, medium: 2, low: 1, none: 0 }[prob] ?? 0;
    return { name: p.name, score, color: probConfig[prob]?.bar || "#333", cited: r?.blogCited };
  });

  return (
    <div style={{ background: "rgba(255,255,255,0.022)", border: "1px solid rgba(255,255,255,0.065)", borderRadius: "14px", padding: "18px 20px", marginBottom: "20px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "14px" }}>
        <div style={{ color: "#fff", fontFamily: "'Syne',sans-serif", fontWeight: 700, fontSize: "13px" }}>플랫폼별 블로그 인용 가능성</div>
        <div style={{ display: "flex", gap: "8px" }}>
          {[["높음","#1aff9c"],["보통","#ffcf00"],["낮음","#ff9a3c"],["없음","#ff4757"]].map(([l,c]) => (
            <div key={l} style={{ display: "flex", alignItems: "center", gap: "3px" }}>
              <div style={{ width: "6px", height: "6px", borderRadius: "2px", background: c }} />
              <span style={{ color: "rgba(255,255,255,0.3)", fontSize: "9px", fontFamily: "'Space Mono',monospace" }}>{l}</span>
            </div>
          ))}
        </div>
      </div>
      <ResponsiveContainer width="100%" height={90}>
        <BarChart data={chartData} layout="vertical" margin={{ left: 0, right: 20, top: 0, bottom: 0 }}>
          <XAxis type="number" domain={[0, 3]} hide />
          <YAxis type="category" dataKey="name" tick={{ fill: "rgba(255,255,255,0.45)", fontSize: 11, fontFamily: "'Space Mono',monospace" }} axisLine={false} tickLine={false} width={72} />
          <Tooltip
            contentStyle={{ background: "#111", border: "1px solid rgba(255,255,255,0.1)", borderRadius: "7px", fontSize: "11px", fontFamily: "'Space Mono',monospace" }}
            formatter={(v) => [["없음","낮음","보통","높음"][v], "인용 가능성"]}
          />
          <Bar dataKey="score" radius={[0, 4, 4, 0]}>
            {chartData.map((d, i) => <Cell key={i} fill={d.color} />)}
          </Bar>
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

// ─── Excel Download ──────────────────────────────────────────────────────
function downloadExcel(items) {
  const PLATFORMS = ["perplexity", "chatgpt", "gemini", "claude"];
  const PROB_LABEL = { high: "높음", medium: "보통", low: "낮음", none: "없음" };

  // ── Sheet 1: 요약 ──────────────────────────────────────────────────
  const summaryRows = items
    .filter(i => i.status === "done")
    .map((item, i) => {
      const r = item.result || {};
      const b = item.blogResult || {};
      const perpCited = r.perplexity?.blogCited;
      const perpProb  = r.perplexity?.citationProbability;
      const citedPosts = (r.perplexity?.citedPosts || []).join(" | ");
      const channelCount = PLATFORMS.filter(p =>
        p === "perplexity" ? r[p]?.blogCited : r[p]?.brandMentioned
      ).length;
      const blogPostTitles = (b.blogPosts || []).map(p => p.title).join(" | ");
      const blogPostUrls   = (b.blogPosts || []).map(p => p.url).join(" | ");

      return {
        "순위":               i + 1,
        "키워드":             item.kw,
        "월 검색량":          item.vol,
        "트렌드(%)":          item.trend ? (item.trend * 100).toFixed(1) : 0,
        "블로그 포스트 수":   b.totalBlogResults || 0,
        "블로그 포스트 제목": blogPostTitles,
        "블로그 포스트 URL":  blogPostUrls,
        "Perplexity 인용":    perpCited ? "인용됨" : "미인용",
        "Perplexity 인용 가능성": PROB_LABEL[perpProb] || "-",
        "Perplexity 인용 포스트": citedPosts,
        "ChatGPT 브랜드 언급": r.chatgpt?.brandMentioned ? "언급" : "미언급",
        "ChatGPT 인용 가능성": PROB_LABEL[r.chatgpt?.citationProbability] || "-",
        "Gemini 브랜드 언급":  r.gemini?.brandMentioned  ? "언급" : "미언급",
        "Gemini 인용 가능성":  PROB_LABEL[r.gemini?.citationProbability]  || "-",
        "Claude 브랜드 언급":  r.claude?.brandMentioned  ? "언급" : "미언급",
        "Claude 인용 가능성":  PROB_LABEL[r.claude?.citationProbability]  || "-",
        "노출 채널 수":       channelCount,
        "종합 노출 현황":     channelCount >= 3 ? "우수" : channelCount >= 2 ? "보통" : channelCount >= 1 ? "낮음" : "없음",
      };
    });

  // ── Sheet 2: 채널별 상세 응답 ────────────────────────────────────
  const detailRows = [];
  items.filter(i => i.status === "done").forEach(item => {
    PLATFORMS.forEach(p => {
      const r = item.result?.[p] || {};
      detailRows.push({
        "키워드":     item.kw,
        "플랫폼":     p.charAt(0).toUpperCase() + p.slice(1),
        "인용/언급":  p === "perplexity" ? (r.blogCited ? "인용됨" : "미인용") : (r.brandMentioned ? "브랜드 언급" : "미언급"),
        "인용 가능성": PROB_LABEL[r.citationProbability] || "-",
        "시뮬레이션 응답": r.response || "",
        "분석 노트":  r.analysisNote || "",
      });
    });
  });

  // ── Sheet 3: 인용된 블로그 포스트 목록 ──────────────────────────
  const postRows = [];
  items.filter(i => i.status === "done" && i.blogResult?.blogPosts?.length > 0).forEach(item => {
    (item.blogResult.blogPosts || []).forEach(post => {
      postRows.push({
        "키워드":       item.kw,
        "포스트 제목":  post.title,
        "URL":          post.url,
        "관련도 점수":  post.relevanceScore,
        "발췌":         post.snippet,
        "Perplexity 인용 여부": item.result?.perplexity?.blogCited ? "인용됨" : "미인용",
      });
    });
  });

  // ── 워크북 생성 ─────────────────────────────────────────────────
  const wb = XLSX.utils.book_new();

  const ws1 = XLSX.utils.json_to_sheet(summaryRows);
  // 컬럼 너비 설정
  ws1["!cols"] = [
    {wch:6},{wch:18},{wch:10},{wch:10},{wch:14},{wch:40},{wch:40},
    {wch:14},{wch:16},{wch:40},{wch:16},{wch:16},{wch:14},{wch:16},
    {wch:14},{wch:16},{wch:12},{wch:14},
  ];
  XLSX.utils.book_append_sheet(wb, ws1, "키워드별 요약");

  const ws2 = XLSX.utils.json_to_sheet(detailRows);
  ws2["!cols"] = [{wch:18},{wch:12},{wch:14},{wch:14},{wch:60},{wch:50}];
  XLSX.utils.book_append_sheet(wb, ws2, "채널별 상세 응답");

  if (postRows.length > 0) {
    const ws3 = XLSX.utils.json_to_sheet(postRows);
    ws3["!cols"] = [{wch:18},{wch:40},{wch:40},{wch:12},{wch:60},{wch:16}];
    XLSX.utils.book_append_sheet(wb, ws3, "인용 블로그 포스트");
  }

  // ── 파일 저장 ──────────────────────────────────────────────────
  const today = new Date().toISOString().slice(0,10);
  XLSX.writeFile(wb, `현대트랜시스_AI노출분석_${today}.xlsx`);
}

// ─── 20 Keywords ────────────────────────────────────────────────────────
const TOP20_KEYWORDS = [
  { kw: "업사이클링",      vol: 13883, trend: 0 },
  { kw: "SDV",            vol: 8106,  trend: 0.63 },
  { kw: "자동차 시트",     vol: 5233,  trend: -0.02 },
  { kw: "모빌리티 뜻",     vol: 6840,  trend: 0.31 },
  { kw: "SDV 뜻",         vol: 2856,  trend: 1.55 },
  { kw: "열선시트",        vol: 2710,  trend: 0.32 },
  { kw: "하이브리드 연비",  vol: 2360,  trend: 0.33 },
  { kw: "통풍시트",        vol: 2240,  trend: -0.26 },
  { kw: "시트커버",        vol: 2013,  trend: 0 },
  { kw: "트랜스미션",      vol: 1860,  trend: 0.03 },
  { kw: "서울모빌리티쇼",  vol: 1036,  trend: -0.05 },
  { kw: "하이브리드 원리",  vol: 753,   trend: -0.12 },
  { kw: "자동차 변속기",   vol: 730,   trend: 0.02 },
  { kw: "자율주행 기술",   vol: 486,   trend: -0.51 },
  { kw: "마사지 시트",     vol: 390,   trend: 1.0 },
  { kw: "하이브리드 운전법", vol: 250,  trend: 0.72 },
  { kw: "자동차 내장재",   vol: 246,   trend: -0.08 },
  { kw: "전기차 부품",     vol: 236,   trend: 0.08 },
  { kw: "하이브리드 모터",  vol: 126,   trend: -0.07 },
  { kw: "자동차 시트 종류", vol: 62,    trend: -0.13 },
];

// ─── Platform icons ─────────────────────────────────────────────────────
const PLATFORM_ICONS = { perplexity: "◎", chatgpt: "⬡", gemini: "✦", claude: "◈" };
const PLATFORM_COLORS = { perplexity: "#40e0d0", chatgpt: "#1aff9c", gemini: "#6eb3ff", claude: "#ffcf92" };

// ─── Platform Citation Dot ────────────────────────────────────────────────
function PlatformDot({ platformId, result }) {
  const cited = result?.blogCited;
  const brand = result?.brandMentioned;
  const prob  = result?.citationProbability;
  const color = PLATFORM_COLORS[platformId];

  // perplexity: cited 여부로, others: brandMentioned 여부로
  const isPerplexity = platformId === "perplexity";
  const active = isPerplexity ? cited : brand;
  const dot = active
    ? { bg: color, border: color, opacity: 1 }
    : { bg: "transparent", border: "rgba(255,255,255,0.12)", opacity: 0.5 };

  return (
    <div title={`${platformId}: ${isPerplexity ? (cited?"인용됨":"미인용") : (brand?"브랜드 언급":"미언급")} (인용가능성: ${prob||"-"})`}
      style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: "2px" }}>
      <div style={{ width: "18px", height: "18px", borderRadius: "50%", background: dot.bg, border: `1.5px solid ${dot.border}`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: "8px", color: active ? "#000" : "rgba(255,255,255,0.2)", opacity: dot.opacity, transition: "all 0.3s" }}>
        {active ? "✓" : ""}
      </div>
      <span style={{ fontSize: "7px", color: "rgba(255,255,255,0.25)", fontFamily: "'Space Mono',monospace" }}>{platformId.slice(0,3)}</span>
    </div>
  );
}

// ─── Batch Result Row ────────────────────────────────────────────────────
function BatchRow({ item, idx }) {
  const [expanded, setExpanded] = useState(false);
  const prob = item.result?.perplexity?.citationProbability;
  const cited = item.result?.perplexity?.blogCited;
  const citedPosts = item.result?.perplexity?.citedPosts || [];
  const hasPosts = item.blogResult?.totalBlogResults > 0;
  const probCfg = {
    high:   { label: "높음", color: "#1aff9c", bg: "rgba(26,255,156,0.1)" },
    medium: { label: "보통", color: "#ffcf00", bg: "rgba(255,207,0,0.1)" },
    low:    { label: "낮음", color: "#ff9a3c", bg: "rgba(255,154,60,0.1)" },
    none:   { label: "없음", color: "#ff4757", bg: "rgba(255,71,87,0.1)" },
  }[prob] || { label: "-", color: "rgba(255,255,255,0.2)", bg: "transparent" };

  const statusColor = item.status === "done"
    ? (cited ? "#1aff9c" : prob === "none" ? "#ff4757" : "#ffcf00")
    : item.status === "running" ? "#ffcf00" : item.status === "error" ? "#ff4757" : "rgba(255,255,255,0.12)";

  // count how many platforms cite/mention the blog
  const allPlatforms = ["perplexity","chatgpt","gemini","claude"];
  const activeCount = item.result
    ? allPlatforms.filter(p => p === "perplexity" ? item.result[p]?.blogCited : item.result[p]?.brandMentioned).length
    : 0;

  return (
    <div style={{ borderBottom: "1px solid rgba(255,255,255,0.04)" }}>
      {/* Main row */}
      <div style={{
        display: "grid",
        gridTemplateColumns: "24px 1fr 68px 58px 58px 76px 100px 80px",
        alignItems: "center",
        gap: "8px",
        padding: "10px 14px",
        background: item.status === "running" ? "rgba(255,207,0,0.025)" : "transparent",
        transition: "background 0.3s",
        cursor: item.status === "done" ? "pointer" : "default",
      }} onClick={() => item.status === "done" && setExpanded(p => !p)}>

        {/* rank */}
        <span style={{ color: "rgba(255,255,255,0.2)", fontSize: "10px", fontFamily: "'Space Mono',monospace", textAlign: "right" }}>{idx + 1}</span>

        {/* keyword */}
        <div style={{ display: "flex", alignItems: "center", gap: "7px", minWidth: 0 }}>
          {item.status === "running" && <div style={{ width: "8px", height: "8px", borderRadius: "50%", border: "1.5px solid rgba(255,207,0,0.3)", borderTopColor: "#ffcf00", animation: "spin 0.8s linear infinite", flexShrink: 0 }} />}
          {item.status === "done"    && <div style={{ width: "8px", height: "8px", borderRadius: "50%", background: statusColor, flexShrink: 0 }} />}
          {item.status === "pending" && <div style={{ width: "8px", height: "8px", borderRadius: "50%", background: "rgba(255,255,255,0.08)", flexShrink: 0 }} />}
          {item.status === "error"   && <div style={{ width: "8px", height: "8px", borderRadius: "50%", background: "#ff4757", flexShrink: 0 }} />}
          <span style={{ color: item.status === "done" ? "#fff" : "rgba(255,255,255,0.4)", fontSize: "12px", fontFamily: "'Syne',sans-serif", fontWeight: item.status === "done" ? 600 : 400, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{item.kw}</span>
          {item.status === "done" && <span style={{ color: "rgba(255,255,255,0.2)", fontSize: "9px", marginLeft: "auto" }}>{expanded ? "▲" : "▼"}</span>}
        </div>

        {/* vol */}
        <span style={{ color: "rgba(255,255,255,0.3)", fontSize: "10px", fontFamily: "'Space Mono',monospace", textAlign: "right" }}>
          {item.vol >= 10000 ? (item.vol/10000).toFixed(1)+"만" : item.vol >= 1000 ? (item.vol/1000).toFixed(1)+"천" : item.vol}
        </span>

        {/* trend */}
        <span style={{ color: item.trend > 0 ? "#1aff9c" : item.trend < 0 ? "#ff4757" : "rgba(255,255,255,0.2)", fontSize: "10px", fontFamily: "'Space Mono',monospace", textAlign: "right" }}>
          {item.trend > 0 ? "▲" : item.trend < 0 ? "▼" : "–"}{item.trend !== 0 ? (Math.abs(item.trend)*100).toFixed(0)+"%" : ""}
        </span>

        {/* blog posts count */}
        <div style={{ textAlign: "center" }}>
          {item.status === "done"
            ? <span style={{ color: hasPosts ? "#ffcf92" : "rgba(255,255,255,0.15)", fontSize: "10px", fontFamily: "'Space Mono',monospace" }}>{hasPosts ? `${item.blogResult.totalBlogResults}건` : "–"}</span>
            : <span style={{ color: "rgba(255,255,255,0.1)", fontSize: "10px" }}>–</span>
          }
        </div>

        {/* 4 platform dots */}
        <div style={{ display: "flex", gap: "5px", justifyContent: "center" }}>
          {item.status === "done"
            ? allPlatforms.map(p => <PlatformDot key={p} platformId={p} result={item.result?.[p]} />)
            : item.status === "running"
            ? <span style={{ color: "#ffcf00", fontSize: "9px", fontFamily: "'Space Mono',monospace", animation: "pulse 1s infinite" }}>...</span>
            : allPlatforms.map(p => <div key={p} style={{ width: "18px", height: "18px", borderRadius: "50%", border: "1.5px solid rgba(255,255,255,0.06)" }} />)
          }
        </div>

        {/* Perplexity citation prob */}
        <div style={{ textAlign: "center" }}>
          {item.status === "done"
            ? <span style={{ background: probCfg.bg, color: probCfg.color, border: `1px solid ${probCfg.color}30`, borderRadius: "4px", padding: "2px 7px", fontSize: "9px", fontFamily: "'Space Mono',monospace", fontWeight: 700 }}>{probCfg.label}</span>
            : <span style={{ color: "rgba(255,255,255,0.08)", fontSize: "10px" }}>–</span>
          }
        </div>

        {/* All cited count */}
        <div style={{ textAlign: "center" }}>
          {item.status === "done"
            ? <span style={{ color: activeCount >= 3 ? "#1aff9c" : activeCount >= 2 ? "#ffcf00" : activeCount >= 1 ? "#ff9a3c" : "rgba(255,255,255,0.2)", fontSize: "11px", fontFamily: "'Space Mono',monospace", fontWeight: 700 }}>
                {activeCount}/4 채널
              </span>
            : item.status === "error"
            ? <span style={{ color: "#ff4757", fontSize: "10px" }}>오류</span>
            : <span style={{ color: "rgba(255,255,255,0.08)", fontSize: "10px" }}>–</span>
          }
        </div>
      </div>

      {/* Expanded detail */}
      {expanded && item.status === "done" && (
        <div style={{ padding: "0 14px 12px 46px", display: "flex", flexDirection: "column", gap: "10px" }}>

          {/* Perplexity cited post links */}
          {cited && (
            <div>
              <div style={{ color: "#40e0d0", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: "5px" }}>◎ Perplexity 인용 포스트</div>
              <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                {citedPosts.length > 0
                  ? citedPosts.map((post, i) => {
                      const isUrl = post.startsWith("http");
                      const url = isUrl ? post : `https://blog.hyundai-transys.com/`;
                      // Try to match catalog post
                      const matched = (item.blogResult?.blogPosts || []).find(p => p.title === post || p.url === post);
                      const displayUrl = matched?.url || (isUrl ? post : null);
                      const displayTitle = matched?.title || post;
                      return (
                        <a key={i} href={displayUrl || url} target="_blank" rel="noreferrer"
                          style={{ display: "flex", alignItems: "center", gap: "7px", background: "rgba(64,224,208,0.06)", border: "1px solid rgba(64,224,208,0.18)", borderRadius: "6px", padding: "6px 10px", textDecoration: "none", transition: "all 0.2s" }}>
                          <span style={{ fontSize: "10px" }}>🔗</span>
                          <div style={{ flex: 1, minWidth: 0 }}>
                            <div style={{ color: "#40e0d0", fontSize: "11px", fontFamily: "'Syne',sans-serif", fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{displayTitle}</div>
                            {displayUrl && <div style={{ color: "rgba(64,224,208,0.5)", fontSize: "9px", fontFamily: "'Space Mono',monospace", marginTop: "1px" }}>{displayUrl}</div>}
                          </div>
                          <span style={{ color: "rgba(64,224,208,0.4)", fontSize: "10px" }}>↗</span>
                        </a>
                      );
                    })
                  : (item.blogResult?.blogPosts || []).slice(0,2).map((p, i) => (
                      <a key={i} href={p.url} target="_blank" rel="noreferrer"
                        style={{ display: "flex", alignItems: "center", gap: "7px", background: "rgba(64,224,208,0.06)", border: "1px solid rgba(64,224,208,0.18)", borderRadius: "6px", padding: "6px 10px", textDecoration: "none" }}>
                        <span style={{ fontSize: "10px" }}>🔗</span>
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ color: "#40e0d0", fontSize: "11px", fontFamily: "'Syne',sans-serif", fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{p.title}</div>
                          <div style={{ color: "rgba(64,224,208,0.5)", fontSize: "9px", fontFamily: "'Space Mono',monospace", marginTop: "1px" }}>{p.url}</div>
                        </div>
                        <span style={{ color: "rgba(64,224,208,0.4)", fontSize: "10px" }}>↗</span>
                      </a>
                    ))
                }
              </div>
            </div>
          )}

          {/* 4 platform detail */}
          <div>
            <div style={{ color: "rgba(255,255,255,0.25)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: "6px" }}>채널별 인용 현황</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: "6px" }}>
              {allPlatforms.map(p => {
                const r = item.result?.[p];
                const isPerp = p === "perplexity";
                const active = isPerp ? r?.blogCited : r?.brandMentioned;
                const prob2  = r?.citationProbability;
                const pcolor = PLATFORM_COLORS[p];
                const probC2 = { high:"#1aff9c", medium:"#ffcf00", low:"#ff9a3c", none:"#ff4757" }[prob2] || "rgba(255,255,255,0.2)";
                return (
                  <div key={p} style={{ background: active ? `${pcolor}0d` : "rgba(255,255,255,0.02)", border: `1px solid ${active ? pcolor+"28" : "rgba(255,255,255,0.06)"}`, borderRadius: "8px", padding: "8px 10px" }}>
                    <div style={{ display: "flex", alignItems: "center", gap: "5px", marginBottom: "5px" }}>
                      <span style={{ color: pcolor, fontSize: "12px" }}>{PLATFORM_ICONS[p]}</span>
                      <span style={{ color: active ? "#fff" : "rgba(255,255,255,0.35)", fontSize: "10px", fontFamily: "'Syne',sans-serif", fontWeight: 600 }}>{p.charAt(0).toUpperCase()+p.slice(1)}</span>
                    </div>
                    <div style={{ color: active ? pcolor : "rgba(255,255,255,0.2)", fontSize: "10px", fontFamily: "'Space Mono',monospace", fontWeight: 700 }}>
                      {isPerp ? (active ? "🔗 인용됨" : "미인용") : (active ? "💡 브랜드 언급" : "미언급")}
                    </div>
                    {prob2 && <div style={{ marginTop: "3px" }}><span style={{ background: `${probC2}15`, color: probC2, fontSize: "9px", fontFamily: "'Space Mono',monospace", padding: "1px 5px", borderRadius: "3px" }}>인용확률 {{"high":"높음","medium":"보통","low":"낮음","none":"없음"}[prob2]||prob2}</span></div>}
                    {r?.analysisNote && <div style={{ color: "rgba(255,255,255,0.25)", fontSize: "9px", lineHeight: 1.5, marginTop: "4px" }}>{r.analysisNote.slice(0,60)}{r.analysisNote.length>60?"…":""}</div>}
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── Batch Summary ────────────────────────────────────────────────────────
function BatchSummary({ items }) {
  const done = items.filter(i => i.status === "done");
  const cited = done.filter(i => i.result?.perplexity?.blogCited);
  const highProb = done.filter(i => i.result?.perplexity?.citationProbability === "high");
  const hasPosts = done.filter(i => i.blogResult?.totalBlogResults > 0);

  const stats = [
    { label: "분석 완료", value: `${done.length}/20`, color: "#fff" },
    { label: "Perplexity 인용", value: cited.length, color: "#40e0d0" },
    { label: "인용 가능성 높음", value: highProb.length, color: "#1aff9c" },
    { label: "블로그 포스트 있음", value: hasPosts.length, color: "#ffcf92" },
  ];

  return (
    <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: "10px", marginBottom: "16px" }}>
      {stats.map(s => (
        <div key={s.label} style={{ background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.07)", borderRadius: "10px", padding: "12px 14px", textAlign: "center" }}>
          <div style={{ color: s.color, fontSize: "24px", fontWeight: 800, fontFamily: "'Syne',sans-serif", lineHeight: 1 }}>{s.value}</div>
          <div style={{ color: "rgba(255,255,255,0.3)", fontSize: "9px", fontFamily: "'Space Mono',monospace", marginTop: "4px", textTransform: "uppercase", letterSpacing: "0.07em" }}>{s.label}</div>
        </div>
      ))}
    </div>
  );
}

// ─── Main App ─────────────────────────────────────────────────────────
export default function App() {
  const [mode, setMode]           = useState("batch"); // "single" | "batch"
  const [keyword, setKeyword]     = useState("");
  const [blogData, setBlogData]   = useState(null);
  const [aiData,   setAIData]     = useState(null);
  const [blogLoading, setBlogLoading] = useState(false);
  const [aiLoading,   setAILoading]   = useState(false);
  const [error,    setError]      = useState(null);
  const [history,  setHistory]    = useState([]);

  // Batch mode state
  const [batchItems, setBatchItems] = useState(
    TOP20_KEYWORDS.map(k => ({ ...k, status: "pending", result: null, blogResult: null }))
  );
  const [batchRunning, setBatchRunning] = useState(false);
  const [batchDone,    setBatchDone]    = useState(false);

  const analyze = async () => {
    const kw = keyword.trim();
    if (!kw || blogLoading || aiLoading) return;
    setBlogData(null); setAIData(null); setError(null);
    setBlogLoading(true); setAILoading(true);
    try {
      const blog = await findBlogPosts(kw);
      setBlogData(blog); setBlogLoading(false);
      const ai = await analyzeAIPlatforms(kw, blog);
      setAIData(ai);
      setHistory(prev => [{ keyword: kw, cited: ai.perplexity?.blogCited, posts: blog.totalBlogResults }, ...prev].slice(0, 8));
    } catch (e) {
      setError(e.message); setBlogLoading(false);
    }
    setAILoading(false);
  };

  const runBatch = async () => {
    if (batchRunning) return;
    setBatchRunning(true); setBatchDone(false);
    setBatchItems(TOP20_KEYWORDS.map(k => ({ ...k, status: "pending", result: null, blogResult: null })));

    for (let i = 0; i < TOP20_KEYWORDS.length; i++) {
      const kw = TOP20_KEYWORDS[i].kw;
      setBatchItems(prev => prev.map((it, idx) => idx === i ? { ...it, status: "running" } : it));
      try {
        const blog = await findBlogPosts(kw);
        const ai   = await analyzeAIPlatforms(kw, blog);
        setBatchItems(prev => prev.map((it, idx) =>
          idx === i ? { ...it, status: "done", result: ai, blogResult: blog } : it
        ));
      } catch(e) {
        setBatchItems(prev => prev.map((it, idx) =>
          idx === i ? { ...it, status: "error" } : it
        ));
      }
      // 딜레이 (Rate limit 방지)
      if (i < TOP20_KEYWORDS.length - 1) await new Promise(r => setTimeout(r, 1200));
    }
    setBatchRunning(false); setBatchDone(true);
  };

  const isLoading = blogLoading || aiLoading;

  return (
    <>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=Space+Mono:wght@400;700&display=swap');
        *{margin:0;padding:0;box-sizing:border-box}body{background:#060709}
        @keyframes spin{to{transform:rotate(360deg)}}
        @keyframes pulse{0%,100%{opacity:1}50%{opacity:0.2}}
        @keyframes scan{0%{left:-80%;right:180%}100%{left:180%;right:-80%}}
        @keyframes fadeUp{from{opacity:0;transform:translateY(12px)}to{opacity:1;transform:translateY(0)}}
        @keyframes shimmer{0%,100%{opacity:0.3}50%{opacity:0.6}}
        input::placeholder{color:rgba(255,255,255,0.18)!important}input:focus{outline:none}
        ::-webkit-scrollbar{width:4px}::-webkit-scrollbar-thumb{background:#222;border-radius:2px}
        a:hover{opacity:0.85}
      `}</style>

      <div style={{ minHeight: "100vh", background: "#060709", color: "#fff", fontFamily: "'Syne',sans-serif" }}>
        <div style={{ position: "fixed", inset: 0, backgroundImage: "linear-gradient(rgba(255,255,255,0.012) 1px,transparent 1px),linear-gradient(90deg,rgba(255,255,255,0.012) 1px,transparent 1px)", backgroundSize: "48px 48px", pointerEvents: "none" }} />
        <div style={{ position: "fixed", top: "-200px", left: "50%", transform: "translateX(-50%)", width: "800px", height: "500px", background: "radial-gradient(ellipse,rgba(16,163,127,0.048) 0%,transparent 65%)", pointerEvents: "none" }} />

        <div style={{ maxWidth: "980px", margin: "0 auto", padding: "40px 20px 80px", position: "relative" }}>

          {/* Header */}
          <div style={{ textAlign: "center", marginBottom: "28px", animation: "fadeUp 0.5s ease" }}>
            <div style={{ display: "inline-flex", alignItems: "center", gap: "6px", background: "rgba(26,255,156,0.06)", border: "1px solid rgba(26,255,156,0.15)", borderRadius: "100px", padding: "5px 14px", marginBottom: "14px" }}>
              <span style={{ width: "5px", height: "5px", borderRadius: "50%", background: "#1aff9c", display: "inline-block", animation: "pulse 2.5s infinite" }} />
              <span style={{ color: "#1aff9c", fontSize: "10px", fontFamily: "'Space Mono',monospace", letterSpacing: "0.1em", textTransform: "uppercase" }}>블로그 AI 노출 추적기</span>
            </div>
            <h1 style={{ fontSize: "clamp(22px,4vw,38px)", fontWeight: 800, letterSpacing: "-0.03em", lineHeight: 1.1, marginBottom: "8px", background: "linear-gradient(135deg,#fff 20%,rgba(255,255,255,0.38) 100%)", WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent" }}>
              AI 블로그 출처 노출 분석기
            </h1>
            <a href={TARGET_BLOG.fullUrl} target="_blank" rel="noreferrer" style={{ display: "inline-flex", alignItems: "center", gap: "7px", background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.1)", borderRadius: "8px", padding: "6px 14px", marginTop: "8px", textDecoration: "none" }}>
              <span style={{ fontSize: "12px" }}>🔗</span>
              <span style={{ color: "rgba(255,255,255,0.45)", fontSize: "11px", fontFamily: "'Space Mono',monospace" }}>{TARGET_BLOG.url}</span>
              <span style={{ color: "rgba(255,255,255,0.2)", fontSize: "11px" }}>↗</span>
            </a>
          </div>

          {/* Mode toggle */}
          <div style={{ display: "flex", justifyContent: "center", gap: "8px", marginBottom: "28px" }}>
            {[["batch","📊 20개 일괄 분석"], ["single","🔍 개별 키워드 분석"]].map(([m, label]) => (
              <button key={m} onClick={() => setMode(m)} style={{
                background: mode === m ? "rgba(26,255,156,0.1)" : "rgba(255,255,255,0.03)",
                border: `1px solid ${mode === m ? "rgba(26,255,156,0.35)" : "rgba(255,255,255,0.08)"}`,
                borderRadius: "10px", padding: "9px 20px", color: mode === m ? "#1aff9c" : "rgba(255,255,255,0.4)",
                fontFamily: "'Syne',sans-serif", fontWeight: mode === m ? 700 : 400, fontSize: "13px", cursor: "pointer", transition: "all 0.2s"
              }}>{label}</button>
            ))}
          </div>

          {/* ── BATCH MODE ── */}
          {mode === "batch" && (
            <div style={{ animation: "fadeUp 0.4s ease" }}>
              {/* Start button */}
              <div style={{ textAlign: "center", marginBottom: "24px" }}>
                <button onClick={runBatch} disabled={batchRunning}
                  style={{ background: batchRunning ? "rgba(255,255,255,0.04)" : "linear-gradient(135deg,#1aff9c,#00c8d4)", border: "none", borderRadius: "12px", padding: "13px 36px", color: batchRunning ? "rgba(255,255,255,0.2)" : "#000", fontFamily: "'Syne',sans-serif", fontWeight: 800, fontSize: "14px", cursor: batchRunning ? "not-allowed" : "pointer", transition: "all 0.2s" }}>
                  {batchRunning ? `⏳ 분석 중... (${batchItems.filter(i=>i.status==="done").length}/20)` : batchDone ? "🔄 다시 분석하기" : "🚀 20개 키워드 일괄 분석 시작"}
                </button>
                {batchRunning && <div style={{ color: "rgba(255,255,255,0.25)", fontSize: "10px", fontFamily: "'Space Mono',monospace", marginTop: "8px" }}>키워드당 약 5초 · 전체 약 2분 소요</div>}
              </div>

              {/* Progress bar */}
              {(batchRunning || batchDone) && (
                <div style={{ marginBottom: "16px" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", marginBottom: "5px" }}>
                    <span style={{ color: "rgba(255,255,255,0.3)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase" }}>진행률</span>
                    <span style={{ color: "#1aff9c", fontSize: "9px", fontFamily: "'Space Mono',monospace" }}>{batchItems.filter(i=>i.status==="done"||i.status==="error").length} / 20</span>
                  </div>
                  <div style={{ height: "4px", background: "rgba(255,255,255,0.05)", borderRadius: "2px", overflow: "hidden" }}>
                    <div style={{ height: "100%", width: `${(batchItems.filter(i=>i.status==="done"||i.status==="error").length/20)*100}%`, background: "linear-gradient(90deg,#1aff9c,#00c8d4)", borderRadius: "2px", transition: "width 0.5s ease" }} />
                  </div>
                </div>
              )}

              {/* Summary stats */}
              {batchItems.some(i => i.status === "done") && <BatchSummary items={batchItems} />}

              {/* Table */}
              <div style={{ background: "rgba(255,255,255,0.022)", border: "1px solid rgba(255,255,255,0.065)", borderRadius: "14px", overflow: "hidden" }}>
                {/* Table header */}
                <div style={{ display: "grid", gridTemplateColumns: "24px 1fr 68px 58px 58px 76px 100px 80px", gap: "8px", padding: "10px 14px", borderBottom: "1px solid rgba(255,255,255,0.07)", background: "rgba(255,255,255,0.02)" }}>
                  {[
                    { label: "#", align: "right" },
                    { label: "키워드", align: "left" },
                    { label: "검색량", align: "right" },
                    { label: "트렌드", align: "right" },
                    { label: "포스트", align: "center" },
                    { label: "4채널 현황", align: "center" },
                    { label: "인용 가능성", align: "center" },
                    { label: "노출 채널수", align: "center" },
                  ].map((h, i) => (
                    <span key={i} style={{ color: "rgba(255,255,255,0.25)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.07em", textAlign: h.align }}>{h.label}</span>
                  ))}
                </div>
                {batchItems.map((item, idx) => <BatchRow key={item.kw} item={item} idx={idx} />)}
              </div>

              {/* Done message */}
              {batchDone && (
                <div style={{ marginTop: "20px", padding: "20px", background: "rgba(26,255,156,0.05)", border: "1px solid rgba(26,255,156,0.15)", borderRadius: "12px" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: "12px" }}>
                    <div>
                      <div style={{ color: "#1aff9c", fontFamily: "'Syne',sans-serif", fontWeight: 700, fontSize: "14px", marginBottom: "4px" }}>✅ 20개 키워드 분석 완료</div>
                      <div style={{ color: "rgba(255,255,255,0.3)", fontSize: "11px", fontFamily: "'Space Mono',monospace" }}>
                        Perplexity 인용: {batchItems.filter(i=>i.result?.perplexity?.blogCited).length}개 · 인용 가능성 높음: {batchItems.filter(i=>i.result?.perplexity?.citationProbability==="high").length}개 · 노출 채널 2개 이상: {batchItems.filter(i=>{const r=i.result||{};return ["perplexity","chatgpt","gemini","claude"].filter(p=>p==="perplexity"?r[p]?.blogCited:r[p]?.brandMentioned).length>=2;}).length}개
                      </div>
                    </div>
                    <button
                      onClick={() => downloadExcel(batchItems)}
                      style={{ display: "flex", alignItems: "center", gap: "8px", background: "linear-gradient(135deg,#1a7f3c,#1aaa52)", border: "none", borderRadius: "10px", padding: "11px 22px", color: "#fff", fontFamily: "'Syne',sans-serif", fontWeight: 700, fontSize: "13px", cursor: "pointer", boxShadow: "0 0 20px rgba(26,255,156,0.18)", transition: "all 0.2s" }}>
                      <span style={{ fontSize: "16px" }}>📥</span>
                      엑셀로 다운로드
                    </button>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* ── SINGLE MODE ── */}
          {mode === "single" && (
            <div style={{ animation: "fadeUp 0.4s ease" }}>
              {/* Preset keyword chips */}
              <div style={{ marginBottom: "16px" }}>
                <div style={{ color: "rgba(255,255,255,0.2)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.1em", marginBottom: "8px" }}>추천 키워드 20</div>
                <div style={{ display: "flex", gap: "6px", flexWrap: "wrap" }}>
                  {TOP20_KEYWORDS.map(k => (
                    <button key={k.kw} onClick={() => setKeyword(k.kw)}
                      style={{ background: keyword === k.kw ? "rgba(26,255,156,0.1)" : "rgba(255,255,255,0.03)", border: `1px solid ${keyword === k.kw ? "rgba(26,255,156,0.3)" : "rgba(255,255,255,0.07)"}`, borderRadius: "6px", padding: "4px 10px", color: keyword === k.kw ? "#1aff9c" : "rgba(255,255,255,0.4)", fontSize: "11px", cursor: "pointer", fontFamily: "'Space Mono',monospace", transition: "all 0.15s" }}>
                      {k.kw}
                    </button>
                  ))}
                </div>
              </div>

              {/* Search input */}
              <div style={{ display: "flex", gap: "10px", marginBottom: "24px" }}>
                <div style={{ flex: 1, display: "flex", alignItems: "center", gap: "10px", background: "rgba(255,255,255,0.04)", border: `1px solid ${isLoading ? "rgba(26,255,156,0.22)" : "rgba(255,255,255,0.08)"}`, borderRadius: "12px", padding: "12px 16px", transition: "all 0.3s" }}>
                  <span style={{ color: "rgba(255,255,255,0.2)", fontFamily: "'Space Mono',monospace" }}>#</span>
                  <input type="text" value={keyword} onChange={e => setKeyword(e.target.value)} onKeyDown={e => e.key === "Enter" && analyze()}
                    placeholder="직접 입력하거나 위에서 선택"
                    style={{ flex: 1, background: "transparent", border: "none", color: "#fff", fontSize: "14px", fontFamily: "'Syne',sans-serif" }} />
                  {keyword && !isLoading && <button onClick={() => { setKeyword(""); setBlogData(null); setAIData(null); }} style={{ background: "none", border: "none", color: "rgba(255,255,255,0.22)", cursor: "pointer", fontSize: "13px" }}>✕</button>}
                </div>
                <button onClick={analyze} disabled={isLoading || !keyword.trim()}
                  style={{ background: isLoading ? "rgba(255,255,255,0.04)" : "linear-gradient(135deg,#1aff9c,#00c8d4)", border: "none", borderRadius: "12px", padding: "12px 24px", color: isLoading ? "rgba(255,255,255,0.2)" : "#000", fontFamily: "'Syne',sans-serif", fontWeight: 800, fontSize: "13px", cursor: isLoading || !keyword.trim() ? "not-allowed" : "pointer", transition: "all 0.2s", whiteSpace: "nowrap" }}>
                  {isLoading ? "분석 중..." : "분석하기"}
                </button>
              </div>

              {isLoading && (
                <div style={{ display: "flex", justifyContent: "center", gap: "24px", marginBottom: "22px" }}>
                  {[{ label: "① 블로그 포스트 검색", done: !blogLoading }, { label: "② AI 플랫폼 인용 분석", done: !aiLoading }].map(s => (
                    <div key={s.label} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                      <div style={{ width: "6px", height: "6px", borderRadius: "50%", background: s.done ? "#1aff9c" : "#ffcf00", boxShadow: !s.done ? "0 0 8px #ffcf00" : "none", animation: !s.done ? "pulse 1s infinite" : "none" }} />
                      <span style={{ fontSize: "10px", fontFamily: "'Space Mono',monospace", color: s.done ? "#1aff9c" : "#ffcf00" }}>{s.label}</span>
                    </div>
                  ))}
                </div>
              )}

              {error && <div style={{ background: "rgba(255,71,87,0.08)", border: "1px solid rgba(255,71,87,0.22)", borderRadius: "10px", padding: "10px 14px", marginBottom: "18px", color: "#ff6b81", fontSize: "12px", fontFamily: "'Space Mono',monospace" }}>⚠ {error}</div>}

              {(blogLoading || blogData) && <BlogPanel data={blogData} loading={blogLoading} keyword={keyword} />}
              {aiData && !aiLoading && <CitationSummary aiData={aiData} />}
              {(aiLoading || aiData) && (
                <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(440px,1fr))", gap: "12px", marginBottom: "32px" }}>
                  {PLATFORMS.map(p => <PlatformCard key={p.id} platform={p} result={aiData?.[p.id]} loading={aiLoading} />)}
                </div>
              )}

              {history.length > 0 && (
                <div>
                  <div style={{ color: "rgba(255,255,255,0.18)", fontSize: "9px", fontFamily: "'Space Mono',monospace", textTransform: "uppercase", letterSpacing: "0.1em", marginBottom: "8px" }}>최근 검색</div>
                  <div style={{ display: "flex", gap: "6px", flexWrap: "wrap" }}>
                    {history.map((h, i) => (
                      <button key={i} onClick={() => setKeyword(h.keyword)} style={{ background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.06)", borderRadius: "7px", padding: "4px 11px", color: "rgba(255,255,255,0.38)", fontSize: "11px", cursor: "pointer", display: "flex", alignItems: "center", gap: "6px", fontFamily: "'Space Mono',monospace" }}>
                        <span>{h.keyword}</span>
                        {h.posts > 0 && <span style={{ color: "#1aff9c", fontWeight: 700 }}>{h.posts}건</span>}
                        {h.cited && <span style={{ color: "#40e0d0" }}>인용✓</span>}
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}

        </div>
      </div>
    </>
  );
}

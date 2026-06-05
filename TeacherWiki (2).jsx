/**
 * 티처위키 (TeacherWiki)
 * version: 1.0.1
 * date: 2026-04-26
 * changes: window.storage → localStorage (외부 실행 대응)
 * description: 티처빌원격교육연수원 내부용 교사 정보 관리 플랫폼
 */
import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
const _notoFont = (() => { const l = document.createElement("link"); l.rel = "stylesheet"; l.href = "https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700&display=swap"; document.head.appendChild(l); })();

const INITIAL_TEACHERS = [
  {
    id: "t001", name: "김민지", affiliation: "서울 강남초등학교", position: "교사", subject: "수학",
    contact: "010-1234-5678", email: "kimminji@school.kr", teachervilId: "minji_math", activityName: "수학요정",
    photo: null,
    tags: ["수학", "초등교육", "창의수학", "STEAM"],
    mediaAppearances: [
      { id: "m1", type: "방송", content: "EBS 수학탐험대 출연 (2023)", url: "https://www.ebs.co.kr" },
      { id: "m2", type: "도서", content: "『초등 수학 완전정복』 저자 (2022)", url: "" },
      { id: "m3", type: "뉴스", content: "조선일보 수학교육 혁신 인터뷰 (2023.05)", url: "https://www.chosun.com" }
    ],
    communities: ["수학교사모임", "STEAM교육연구회", "교육과정연구회"],
    lectureHistory: [
      { id: "l1", date: "2024-03", title: "초등 수학 창의교육의 실제", type: "직무연수", status: "아이스크림연수원", url: "https://www.teacherville.co.kr" },
      { id: "l2", date: "2023-11", title: "STEAM 수업 설계와 평가", type: "직무연수", status: "한국교원연수원", url: "" }
    ],
    schoolLevel: "초등",
    memos: [
      { id: "memo1", date: "2024-01-15", author: "박OO 팀장", content: "소통이 원활하고 학습자 중심 강의 스타일. 준비성 탁월. 재섭외 적극 추천." },
      { id: "memo2", date: "2023-12-02", author: "이OO 담당자", content: "섭외 시 2달 전 연락 필요. 학교 일정 매우 바쁨." }
    ],
    createdAt: "2024-01-01", updatedAt: "2024-03-15"
  },
  {
    id: "t002", name: "이준호", affiliation: "경기 분당중학교", position: "교사", subject: "과학",
    contact: "010-9876-5432", email: "leejunho@edu.kr", teachervilId: "science_jun", activityName: "실험왕",
    photo: null,
    tags: ["과학", "중등교육", "실험수업", "환경교육", "SW교육"],
    mediaAppearances: [
      { id: "m4", type: "방송", content: "KBS 사이언스 타임 패널 (2022)", url: "" },
      { id: "m5", type: "도서", content: "『중학 과학 실험 가이드』 공저 (2021)", url: "" }
    ],
    communities: ["과학교사협회", "환경교육연구회"],
    lectureHistory: [
      { id: "l3", date: "2024-02", title: "중등 과학 탐구실험 지도법", type: "직무연수", status: "아이스크림연수원", url: "" },
      { id: "l4", date: "2023-09", title: "환경교육 실천 사례", type: "오프라인", status: "한국교원연수원", url: "" },
      { id: "l5", date: "2024-06", title: "SW·AI 융합 과학교육", type: "직무연수", status: "비바샘연수원", url: "" }
    ],
    schoolLevel: "중등",
    memos: [{ id: "memo3", date: "2024-02-20", author: "박OO 팀장", content: "강의 내용은 충실하나 시간 관리에 아쉬움. 다음 섭외 시 진행 가이드 사전 공유 필요." }],
    createdAt: "2023-06-10", updatedAt: "2024-02-20"
  },
  {
    id: "t003", name: "박서연", affiliation: "인천 서구 어울림초등학교", position: "수석교사", subject: "국어",
    contact: "010-5555-7777", email: "parkseo@school.kr", teachervilId: "seoyeon_edu", activityName: null,
    photo: null,
    tags: ["국어", "독서교육", "글쓰기", "초등교육", "문학"],
    mediaAppearances: [
      { id: "m6", type: "도서", content: "『교실에서 만나는 그림책』 저자 (2023)", url: "" },
      { id: "m7", type: "뉴스", content: "교육부 독서교육 우수교사 선정 (2023)", url: "" }
    ],
    communities: ["전국독서교육연구회", "그림책교육모임"],
    lectureHistory: [
      { id: "l6", date: "2024-04", title: "그림책을 활용한 국어 수업", type: "직무연수", status: "비바샘연수원", url: "" },
      { id: "l7", date: "2023-08", title: "독서 토론 수업 설계", type: "직무연수", status: "아이스크림연수원", url: "" }
    ],
    schoolLevel: "초등",
    memos: [{ id: "memo4", date: "2024-03-01", author: "박OO 팀장", content: "최고 강사 중 한 명. 수강생 만족도 매우 높음. VIP 섭외 대상." }],
    createdAt: "2023-08-01", updatedAt: "2024-03-01"
  }
];

const SCHOOL_LEVELS = ["어린이집", "유치원", "초등", "중등", "기타"];

const LEVEL_CFG = {
  "어린이집": { bg: "#FFF8E1", color: "#E65100", border: "#FFD54F" },
  "유치원":   { bg: "#F3E5F5", color: "#6A1B9A", border: "#CE93D8" },
  "초등":     { bg: "#E8F5E9", color: "#1B5E20", border: "#81C784" },
  "중등":     { bg: "#E3F2FD", color: "#0D47A1", border: "#64B5F6" },
  "기타":     { bg: "#F5F5F5", color: "#424242", border: "#BDBDBD" }
};

const MEDIA_CFG = {
  "방송": { bg: "#E8EAF6", color: "#283593" },
  "도서": { bg: "#F3E5F5", color: "#4A148C" },
  "뉴스": { bg: "#E1F5FE", color: "#01579B" }
};

function LevelBadge({ label }) {
  const c = LEVEL_CFG[label] || LEVEL_CFG["기타"];
  return <span style={{ padding: "3px 10px", borderRadius: 4, background: c.bg, color: c.color, border: `1px solid ${c.border}`, fontSize: 12, fontWeight: 600 }}>{label}</span>;
}

function TagPill({ label, onRemove }) {
  return (
    <span style={{ padding: "3px 10px", borderRadius: 100, background: "#EEF0F8", color: "#1A2744", border: "1px solid #CDD0E0", fontSize: 12, fontWeight: 500, display: "inline-flex", alignItems: "center", gap: 4 }}>
      {label}
      {onRemove && <span onClick={() => onRemove(label)} style={{ cursor: "pointer", opacity: 0.5, fontSize: 14, lineHeight: 1 }}>×</span>}
    </span>
  );
}

function SectionHead({ num, title }) {
  return (
    <h2 id={`s${num}`} style={{ fontFamily: "'Noto Sans KR', sans-serif", fontSize: 18, fontWeight: 700, color: "#1A2744", borderBottom: "1.5px solid #DDD8C4", paddingBottom: 8, marginBottom: 16, marginTop: 0 }}>
      {num}. {title}
    </h2>
  );
}

function InfoTable({ rows }) {
  return (
    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
      <tbody>
        {rows.map(([k, v]) => (
          <tr key={k} style={{ borderBottom: "1px solid #EEEBE3" }}>
            <td style={{ padding: "9px 12px", background: "#F5F4EF", color: "#666", fontWeight: 600, width: 110, borderRight: "1px solid #DDD8C4", whiteSpace: "nowrap" }}>{k}</td>
            <td style={{ padding: "9px 12px", color: "#1A2744" }}>{v || "—"}</td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}


function LinkedText({ content, url }) {
  if (url) {
    return (
      <a href={url} target="_blank" rel="noopener noreferrer"
        style={{ color: "#1A5799", textDecoration: "underline", fontSize: 13, lineHeight: 1.6 }}>
        {content}
      </a>
    );
  }
  return <span style={{ fontSize: 13, color: "#333", lineHeight: 1.6 }}>{content}</span>;
}

const PRIVATE_PW = "teacherville12!@";

function TeacherDetail({ teacher, onEdit, onAddMemo, onDelete }) {
  const toc = [[1,"기본 인적사항"],[2,"활동 영역"],[3,"외부 활동"],[4,"강의 이력"],[5,"메모"]];
  const scroll = n => document.getElementById(`s${n}`)?.scrollIntoView({ behavior: "smooth", block: "start" });
  const [unlocked, setUnlocked] = useState(false);
  const [pwInput, setPwInput] = useState("");
  const [pwError, setPwError] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(false);

  const tryUnlock = () => {
    if (pwInput === PRIVATE_PW) { setUnlocked(true); setPwError(false); setPwInput(""); }
    else { setPwError(true); setPwInput(""); setTimeout(() => setPwError(false), 1800); }
  };

  return (
    <div>
      <div style={{ borderBottom: "2px solid #1A2744", paddingBottom: 12, marginBottom: 24, display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 12 }}>
        <div>
          <h1 style={{ fontFamily: "'Noto Sans KR', sans-serif", fontSize: 28, fontWeight: 700, color: "#1A2744", margin: "0 0 10px" }}>{teacher.name}</h1>
          <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap", marginBottom: 8 }}>
            <LevelBadge label={teacher.schoolLevel} />
            {teacher.activityName && <span style={{ fontSize: 13, color: "#888" }}>활동명: <b style={{ color: "#1A2744" }}>{teacher.activityName}</b></span>}
          </div>
          <div style={{ display: "flex", gap: 16, alignItems: "center", flexWrap: "wrap" }}>
            <span style={{ fontSize: 12, color: "#AAA" }}>최초 등록: <b style={{ color: "#888", fontWeight: 500 }}>{teacher.createdAt}</b></span>
            <span style={{ fontSize: 12, color: "#AAA" }}>최종 수정: <b style={{ color: "#888", fontWeight: 500 }}>{teacher.updatedAt}</b></span>
          </div>
        </div>
        <div style={{ display: "flex", gap: 8, flexShrink: 0, paddingTop: 4 }}>
          <button onClick={onEdit} style={{ padding: "7px 16px", background: "#1A2744", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 13, fontWeight: 500 }}>편집</button>
          {confirmDelete ? (
            <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "4px 10px", background: "#FFF5F5", border: "1px solid #EF9A9A", borderRadius: 4 }}>
              <span style={{ fontSize: 12, color: "#B71C1C", whiteSpace: "nowrap" }}>정말 삭제할까?</span>
              <button onClick={onDelete} style={{ padding: "4px 10px", background: "#B71C1C", color: "white", border: "none", borderRadius: 3, cursor: "pointer", fontSize: 12, fontWeight: 600 }}>삭제</button>
              <button onClick={() => setConfirmDelete(false)} style={{ padding: "4px 10px", background: "white", color: "#888", border: "1px solid #DDD", borderRadius: 3, cursor: "pointer", fontSize: 12 }}>취소</button>
            </div>
          ) : (
            <button onClick={() => setConfirmDelete(true)} style={{ padding: "7px 14px", background: "white", color: "#B71C1C", border: "1px solid #EF9A9A", borderRadius: 4, cursor: "pointer", fontSize: 13 }}>삭제</button>
          )}
        </div>
      </div>

      <div style={{ display: "flex", gap: 28 }}>
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ border: "1px solid #DDD8C4", background: "#FAFAF6", borderRadius: 6, padding: "14px 16px", marginBottom: 28, maxWidth: 280 }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: "#1A2744", marginBottom: 8, letterSpacing: 1 }}>목차</div>
            {toc.map(([n, t]) => (
              <div key={n} onClick={() => scroll(n)} style={{ padding: "4px 0", fontSize: 13, color: "#1A5799", cursor: "pointer" }}>{n}. {t}</div>
            ))}
          </div>

          <section style={{ marginBottom: 36 }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
              <SectionHead num={1} title="기본 인적사항" />
              {unlocked && (
                <button onClick={() => setUnlocked(false)} style={{ fontSize: 11, color: "#AAA", background: "none", border: "none", cursor: "pointer", textDecoration: "underline", paddingBottom: 8 }}>잠금</button>
              )}
            </div>
            {unlocked ? (
              <InfoTable rows={[
                ["소속", teacher.affiliation], ["직위", teacher.position], ["담당 과목", teacher.subject],
                ["연락처", teacher.contact], ["이메일", teacher.email],
                ["티처빌 ID", teacher.teachervilId], ["활동명", teacher.activityName], ["학교급", teacher.schoolLevel]
              ]} />
            ) : (
              <div style={{ position: "relative", borderRadius: 6, overflow: "hidden", border: "1px solid #EEE8D5" }}>
                <div style={{ filter: "blur(6px)", pointerEvents: "none", userSelect: "none", opacity: 0.6 }}>
                  <InfoTable rows={[
                    ["소속", teacher.affiliation], ["직위", teacher.position], ["담당 과목", teacher.subject],
                    ["연락처", teacher.contact], ["이메일", teacher.email],
                    ["티처빌 ID", teacher.teachervilId], ["활동명", teacher.activityName], ["학교급", teacher.schoolLevel]
                  ]} />
                </div>
                <div style={{ position: "absolute", inset: 0, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 10, background: "rgba(250,250,246,0.55)" }}>
                  <div style={{ fontSize: 13, color: "#1A2744", fontWeight: 600 }}>🔒 개인정보 보호 중</div>
                  <div style={{ display: "flex", gap: 6 }}>
                    <input
                      type="password" value={pwInput} onChange={e => setPwInput(e.target.value)}
                      onKeyDown={e => e.key === "Enter" && tryUnlock()}
                      placeholder="비밀번호 입력"
                      style={{ padding: "7px 11px", border: `1px solid ${pwError ? "#EF9A9A" : "#CDD0E0"}`, borderRadius: 4, fontSize: 13, outline: "none", width: 150, fontFamily: "inherit", background: pwError ? "#FFF5F5" : "white" }}
                    />
                    <button onClick={tryUnlock} style={{ padding: "7px 14px", background: "#1A2744", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 12, fontWeight: 600 }}>확인</button>
                  </div>
                  {pwError && <div style={{ fontSize: 11, color: "#B71C1C" }}>비밀번호가 틀렸어</div>}
                </div>
              </div>
            )}
          </section>

          <section style={{ marginBottom: 36 }}>
            <SectionHead num={2} title="활동 영역" />
            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 12 }}>
              {teacher.tags.map(tag => <TagPill key={tag} label={tag} />)}
            </div>
            {teacher.communities.length > 0 && (
              <div style={{ fontSize: 13, color: "#555" }}>
                <span style={{ fontWeight: 600, color: "#1A2744" }}>소속 모임</span>{" "}
                {teacher.communities.join(" · ")}
              </div>
            )}
          </section>

          <section style={{ marginBottom: 36 }}>
            <SectionHead num={3} title="외부 활동" />
            {teacher.mediaAppearances.length === 0
              ? <p style={{ color: "#AAA", fontSize: 13 }}>등록된 활동이 없어</p>
              : <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  {teacher.mediaAppearances.map(m => {
                    const mc = MEDIA_CFG[m.type] || { bg: "#F5F5F5", color: "#333" };
                    return (
                      <div key={m.id} style={{ display: "flex", alignItems: "flex-start", gap: 8, padding: "10px 12px", background: "#FAFAF6", border: "1px solid #EEE8D5", borderRadius: 6 }}>
                        <span style={{ padding: "2px 7px", borderRadius: 3, background: mc.bg, color: mc.color, fontSize: 11, fontWeight: 700, whiteSpace: "nowrap" }}>{m.type}</span>
                        <LinkedText content={m.content} url={m.url} />
                      </div>
                    );
                  })}
                </div>
            }
          </section>

          <section style={{ marginBottom: 36 }}>
            <SectionHead num={4} title="강의 이력" />
            {teacher.lectureHistory.length === 0
              ? <p style={{ color: "#AAA", fontSize: 13 }}>등록된 강의가 없어</p>
              : <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                  <thead>
                    <tr style={{ background: "#F5F4EF" }}>
                      {["기간","강의명","유형","구분"].map(h => (
                        <th key={h} style={{ padding: "9px 12px", textAlign: "left", borderBottom: "2px solid #DDD8C4", color: "#555", fontWeight: 600 }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {teacher.lectureHistory.map((l, i) => (
                      <tr key={l.id} style={{ borderBottom: "1px solid #EEEBE3", background: i % 2 ? "#FAFAF6" : "white" }}>
                        <td style={{ padding: "9px 12px", color: "#888", whiteSpace: "nowrap" }}>{l.date}</td>
                        <td style={{ padding: "9px 12px", fontWeight: 500, maxWidth: 280 }}>
                          <LinkedText content={l.title} url={l.url} />
                        </td>
                        <td style={{ padding: "9px 12px" }}>
                          <span style={{ fontSize: 11, padding: "2px 7px", background: l.type === "직무연수" ? "#EEF0F8" : "#FFF8E1", color: l.type === "직무연수" ? "#1A2744" : "#E65100", border: `1px solid ${l.type === "직무연수" ? "#CDD0E0" : "#FFD54F"}`, borderRadius: 3 }}>{l.type}</span>
                        </td>
                        <td style={{ padding: "9px 12px" }}>
                          <span style={{ fontSize: 11, padding: "2px 7px", background: l.status === "아이스크림연수원" ? "#E8F5E9" : l.status === "한국교원연수원" ? "#E3F2FD" : l.status === "티처빌연수원" ? "#EEF0F8" : l.status === "쌤동네" ? "#F3E5F5" : "#FFF8E1", color: l.status === "아이스크림연수원" ? "#1B5E20" : l.status === "한국교원연수원" ? "#0D47A1" : l.status === "티처빌연수원" ? "#1A2744" : l.status === "쌤동네" ? "#6A1B9A" : "#E65100", borderRadius: 3 }}>{l.status}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
            }
          </section>

          <section style={{ marginBottom: 36 }}>
            <SectionHead num={5} title="메모" />
            <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 12 }}>
              <button onClick={onAddMemo} style={{ padding: "7px 14px", background: "#C9873A", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 12, fontWeight: 600 }}>+ 메모 추가</button>
            </div>
            {teacher.memos.length === 0
              ? <p style={{ color: "#AAA", fontSize: 13 }}>등록된 메모가 없어</p>
              : <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  {teacher.memos.map(memo => (
                    <div key={memo.id} style={{ padding: "13px 15px", background: "white", border: "1px solid #EEE8D5", borderLeft: "4px solid #C9873A", borderRadius: "0 6px 6px 0" }}>
                      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
                        <span style={{ fontSize: 12, fontWeight: 700, color: "#1A2744" }}>{memo.author}</span>
                        <span style={{ fontSize: 11, color: "#AAA" }}>{memo.date}</span>
                      </div>
                      <p style={{ margin: 0, fontSize: 13, color: "#444", lineHeight: 1.7 }}>{memo.content}</p>
                    </div>
                  ))}
                </div>
            }

          </section>
        </div>

        <div style={{ width: 185, flexShrink: 0, alignSelf: "flex-start", position: "sticky", top: 0 }}>
          <div style={{ border: "1px solid #DDD8C4", borderRadius: 6, overflow: "hidden" }}>
            <div style={{ background: "#1A2744", color: "white", padding: "10px 12px", fontFamily: "'Noto Sans KR', sans-serif", fontSize: 13, fontWeight: 700, textAlign: "center" }}>{teacher.name}</div>
            <div style={{ background: "#EEF0F8", height: 140, display: "flex", alignItems: "center", justifyContent: "center", overflow: "hidden" }}>
              {teacher.photo
                ? <img src={teacher.photo} alt={teacher.name} style={{ width: "100%", height: "100%", objectFit: "cover" }} />
                : <div style={{ width: 60, height: 60, borderRadius: "50%", background: "#1A2744", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, color: "white", fontFamily: "'Noto Sans KR', sans-serif", fontWeight: 700 }}>{teacher.name[0]}</div>
              }
            </div>
            <div style={{ padding: 12, background: "#FAFAF6" }}>
              {[["소속", teacher.affiliation.split(" ").pop()], ["과목", teacher.subject]].map(([k, v]) => (
                <div key={k} style={{ padding: "7px 0", borderBottom: "1px solid #EEE", fontSize: 12 }}>
                  <div style={{ color: "#888", marginBottom: 2 }}>{k}</div>
                  <div style={{ color: "#1A2744", fontWeight: 600 }}>{v}</div>
                </div>
              ))}
              <div style={{ padding: "7px 0", fontSize: 12 }}>
                <div style={{ color: "#888", marginBottom: 4 }}>학교급</div>
                <LevelBadge label={teacher.schoolLevel} />
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

function ListItem({ teacher, selected, onClick }) {
  const c = LEVEL_CFG[teacher.schoolLevel] || LEVEL_CFG["기타"];
  return (
    <div onClick={onClick} style={{ padding: "12px 14px", cursor: "pointer", borderBottom: "1px solid #EEEBE3", background: selected ? "#EEF0F8" : "transparent", borderLeft: selected ? "3px solid #1A2744" : "3px solid transparent" }}>
      <div style={{ fontFamily: "'Noto Sans KR', sans-serif", fontSize: 15, fontWeight: 700, color: "#1A2744", marginBottom: 3 }}>{teacher.name}</div>
      <div style={{ fontSize: 12, color: "#888", marginBottom: 6 }}>{teacher.affiliation} · {teacher.subject}</div>
      <div style={{ display: "flex", gap: 4, flexWrap: "wrap", alignItems: "center" }}>
        <span style={{ fontSize: 10, padding: "1px 6px", background: c.bg, color: c.color, border: `1px solid ${c.border}`, borderRadius: 3, fontWeight: 600 }}>{teacher.schoolLevel}</span>
        {teacher.tags.slice(0, 2).map(tag => (
          <span key={tag} style={{ fontSize: 10, padding: "1px 6px", background: "#EEF0F8", color: "#1A2744", border: "1px solid #CDD0E0", borderRadius: 100 }}>{tag}</span>
        ))}
      </div>
    </div>
  );
}

function Modal({ title, onClose, children, width = 500 }) {
  return (
    <div style={{ position: "absolute", inset: 0, background: "rgba(10,20,50,0.55)", display: "flex", alignItems: "flex-start", justifyContent: "center", padding: "32px 16px", zIndex: 200 }}>
      <div style={{ background: "white", borderRadius: 8, width: "100%", maxWidth: width, boxShadow: "0 4px 32px rgba(0,0,0,0.18)" }}>
        <div style={{ padding: "16px 20px", borderBottom: "1px solid #EEE", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <h3 style={{ margin: 0, fontFamily: "'Noto Sans KR', sans-serif", fontSize: 17, color: "#1A2744" }}>{title}</h3>
          <button onClick={onClose} style={{ background: "none", border: "none", cursor: "pointer", fontSize: 20, color: "#AAA", lineHeight: 1, padding: "0 4px" }}>×</button>
        </div>
        <div style={{ padding: 20, maxHeight: "65vh", overflowY: "auto" }}>{children}</div>
      </div>
    </div>
  );
}

function FG({ label, children }) {
  return (
    <div style={{ marginBottom: 14 }}>
      <label style={{ display: "block", fontSize: 11, color: "#666", fontWeight: 700, marginBottom: 5, letterSpacing: 0.5, textTransform: "uppercase" }}>{label}</label>
      {children}
    </div>
  );
}

function TF({ value, onChange, placeholder, type = "text" }) {
  return <input type={type} value={value} onChange={e => onChange(e.target.value)} placeholder={placeholder} style={{ width: "100%", padding: "8px 11px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 13, boxSizing: "border-box", fontFamily: "inherit", outline: "none" }} />;
}

function PhotoUpload({ value, onChange }) {
  const ref = useRef();
  const handle = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => onChange(ev.target.result);
    reader.readAsDataURL(file);
  };
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
      <div
        onClick={() => ref.current.click()}
        style={{ width: 72, height: 72, borderRadius: 6, border: "1px dashed #BBB", background: "#F5F4EF", overflow: "hidden", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, cursor: "pointer" }}>
        {value
          ? <img src={value} alt="프로필 미리보기" style={{ width: "100%", height: "100%", objectFit: "cover" }} />
          : <span style={{ fontSize: 28, color: "#AAAAAA", lineHeight: 1 }}>+</span>
        }
      </div>
      <div>
        <button type="button" onClick={() => ref.current.click()} style={{ padding: "7px 14px", border: "1px solid #DDD8C4", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 12, color: "#1A2744" }}>사진 선택</button>
        {value && (
          <button type="button" onClick={() => onChange(null)} style={{ marginLeft: 8, padding: "7px 12px", border: "1px solid #EF9A9A", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 12, color: "#B71C1C" }}>삭제</button>
        )}
        <div style={{ fontSize: 11, color: "#AAA", marginTop: 5 }}>JPG, PNG (2MB 이하 권장)</div>
      </div>
      <input ref={ref} type="file" accept="image/*" onChange={handle} style={{ display: "none" }} />
    </div>
  );
}

const EMPTY_MEDIA = { type: "방송", content: "", url: "" };
const EMPTY_LECTURE = { date: "", title: "", type: "직무연수", status: "완료", url: "" };

function SubSectionHead({ title }) {
  return (
    <div style={{ fontSize: 12, fontWeight: 700, color: "#1A2744", borderBottom: "1px solid #DDD8C4", paddingBottom: 6, marginBottom: 12, marginTop: 4, letterSpacing: 0.3 }}>{title}</div>
  );
}

function ItemRow({ children, onDelete }) {
  return (
    <div style={{ background: "#FAFAF6", border: "1px solid #EEE8D5", borderRadius: 6, padding: "12px 12px 8px", marginBottom: 8, position: "relative" }}>
      {children}
      <button onClick={onDelete} style={{ position: "absolute", top: 8, right: 8, background: "none", border: "none", cursor: "pointer", fontSize: 16, color: "#CCC", lineHeight: 1, padding: "0 3px" }}>×</button>
    </div>
  );
}

function SI({ value, onChange, options, style = {} }) {
  return (
    <select value={value} onChange={e => onChange(e.target.value)}
      style={{ padding: "7px 9px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 12, background: "white", fontFamily: "inherit", ...style }}>
      {options.map(o => <option key={o}>{o}</option>)}
    </select>
  );
}

function AddEditModal({ teacher, onSave, onClose }) {
  const [f, setF] = useState({
    name: teacher?.name || "",
    affiliation: teacher?.affiliation || "",
    position: teacher?.position || "",
    subject: teacher?.subject || "",
    contact: teacher?.contact || "",
    email: teacher?.email || "",
    teachervilId: teacher?.teachervilId || "",
    activityName: teacher?.activityName || "",
    photo: teacher?.photo || null,
    schoolLevel: teacher?.schoolLevel || "초등",
    tags: teacher?.tags ? [...teacher.tags] : [],
    communities: teacher?.communities ? [...teacher.communities] : [],
    mediaAppearances: teacher?.mediaAppearances ? teacher.mediaAppearances.map(m => ({ ...m })) : [],
    lectureHistory: teacher?.lectureHistory ? teacher.lectureHistory.map(l => ({ ...l })) : [],
    tagInput: "",
    communityInput: ""
  });
  const s = (k, v) => setF(p => ({ ...p, [k]: v }));

  const addItem = (listKey, inputKey) => {
    const v = f[inputKey].trim();
    if (v && !f[listKey].includes(v)) s(listKey, [...f[listKey], v]);
    s(inputKey, "");
  };
  const removeItem = (listKey, val) => s(listKey, f[listKey].filter(x => x !== val));

  const updateMedia = (idx, key, val) => {
    const next = f.mediaAppearances.map((m, i) => i === idx ? { ...m, [key]: val } : m);
    s("mediaAppearances", next);
  };
  const addMedia = () => s("mediaAppearances", [...f.mediaAppearances, { ...EMPTY_MEDIA, id: `m${Date.now()}` }]);
  const removeMedia = idx => s("mediaAppearances", f.mediaAppearances.filter((_, i) => i !== idx));

  const updateLecture = (idx, key, val) => {
    const next = f.lectureHistory.map((l, i) => i === idx ? { ...l, [key]: val } : l);
    s("lectureHistory", next);
  };
  const addLecture = () => s("lectureHistory", [...f.lectureHistory, { ...EMPTY_LECTURE, id: `l${Date.now()}` }]);
  const removeLecture = idx => s("lectureHistory", f.lectureHistory.filter((_, i) => i !== idx));

  const iStyle = { width: "100%", padding: "7px 9px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 12, boxSizing: "border-box", fontFamily: "inherit", outline: "none" };

  return (
    <Modal title={teacher ? "교사 정보 편집" : "새 교사 등록"} onClose={onClose} width={620}>
      <FG label="프로필 사진">
        <PhotoUpload value={f.photo} onChange={v => s("photo", v)} />
      </FG>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "0 14px" }}>
        <FG label="이름 *"><TF value={f.name} onChange={v => s("name", v)} /></FG>
        <FG label="소속 학교"><TF value={f.affiliation} onChange={v => s("affiliation", v)} /></FG>
        <FG label="직위"><TF value={f.position} onChange={v => s("position", v)} /></FG>
        <FG label="담당 과목"><TF value={f.subject} onChange={v => s("subject", v)} /></FG>
        <FG label="연락처"><TF value={f.contact} onChange={v => s("contact", v)} /></FG>
        <FG label="이메일"><TF value={f.email} onChange={v => s("email", v)} type="email" /></FG>
        <FG label="티처빌 ID"><TF value={f.teachervilId} onChange={v => s("teachervilId", v)} /></FG>
        <FG label="활동명"><TF value={f.activityName} onChange={v => s("activityName", v)} /></FG>
      </div>
      <FG label="학교급">
        <select value={f.schoolLevel} onChange={e => s("schoolLevel", e.target.value)}
          style={{ width: "100%", padding: "8px 11px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 13, background: "white", fontFamily: "inherit" }}>
          {SCHOOL_LEVELS.map(x => <option key={x}>{x}</option>)}
        </select>
      </FG>
      {[["활동 영역 태그", "tags", "tagInput"], ["소속 모임", "communities", "communityInput"]].map(([lbl, listK, inputK]) => (
        <FG key={lbl} label={lbl}>
          <div style={{ display: "flex", gap: 6, marginBottom: 8 }}>
            <input value={f[inputK]} onChange={e => s(inputK, e.target.value)}
              onKeyDown={e => e.key === "Enter" && (e.preventDefault(), addItem(listK, inputK))}
              placeholder="입력 후 Enter"
              style={{ flex: 1, padding: "8px 10px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 13, fontFamily: "inherit", outline: "none" }} />
            <button onClick={() => addItem(listK, inputK)}
              style={{ padding: "8px 12px", background: "#1A2744", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 12 }}>추가</button>
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>
            {f[listK].map(v => <TagPill key={v} label={v} onRemove={() => removeItem(listK, v)} />)}
          </div>
        </FG>
      ))}

      <FG label="외부 활동">
        <SubSectionHead title="방송 · 도서 · 뉴스 등 외부 활동 목록" />
        {f.mediaAppearances.map((m, idx) => (
          <ItemRow key={m.id} onDelete={() => removeMedia(idx)}>
            <div style={{ display: "grid", gridTemplateColumns: "90px 1fr", gap: 6, marginBottom: 6 }}>
              <SI value={m.type} onChange={v => updateMedia(idx, "type", v)} options={["방송", "도서", "뉴스", "기타"]} />
              <input value={m.content} onChange={e => updateMedia(idx, "content", e.target.value)}
                placeholder="활동 내용 (예: EBS 수학탐험대 출연 2023)" style={{ ...iStyle }} />
            </div>
            <input value={m.url} onChange={e => updateMedia(idx, "url", e.target.value)}
              placeholder="링크 URL (선택사항)" style={{ ...iStyle }} />
          </ItemRow>
        ))}
        <button onClick={addMedia}
          style={{ width: "100%", padding: "8px", border: "1px dashed #AAAACC", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 12, color: "#1A2744" }}>
          + 외부 활동 추가
        </button>
      </FG>

      <FG label="강의 이력">
        <SubSectionHead title="강의 및 연수 이력 목록" />
        {f.lectureHistory.map((l, idx) => (
          <ItemRow key={l.id} onDelete={() => removeLecture(idx)}>
            <div style={{ display: "grid", gridTemplateColumns: "100px 1fr 90px 72px", gap: 6, marginBottom: 6 }}>
              <input value={l.date} onChange={e => updateLecture(idx, "date", e.target.value)}
                placeholder="기간 (예: 2024-03)" style={{ ...iStyle }} />
              <input value={l.title} onChange={e => updateLecture(idx, "title", e.target.value)}
                placeholder="강의명 *" style={{ ...iStyle }} />
              <SI value={l.type} onChange={v => updateLecture(idx, "type", v)} options={["직무연수", "자율연수", "오프라인", "유튜브 라이브", "기타"]} />
              <SI value={l.status} onChange={v => updateLecture(idx, "status", v)} options={["티처빌연수원", "쌤동네", "아이스크림연수원", "한국교원연수원", "비바샘연수원", "기타"]} style={{ gridColumn: "span 1" }} />
            </div>
            <input value={l.url} onChange={e => updateLecture(idx, "url", e.target.value)}
              placeholder="링크 URL (선택사항)" style={{ ...iStyle }} />
          </ItemRow>
        ))}
        <button onClick={addLecture}
          style={{ width: "100%", padding: "8px", border: "1px dashed #AAAACC", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 12, color: "#1A2744" }}>
          + 강의 이력 추가
        </button>
      </FG>

      <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", paddingTop: 8, borderTop: "1px solid #EEE" }}>
        <button onClick={onClose} style={{ padding: "9px 20px", border: "1px solid #DDD", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 13 }}>취소</button>
        <button onClick={() => {
          if (!f.name.trim()) return alert("이름은 필수야!");
          const { tagInput, communityInput, ...data } = f;
          onSave(data);
        }} style={{ padding: "9px 22px", background: "#1A2744", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 13, fontWeight: 600 }}>저장</button>
      </div>
    </Modal>
  );
}

function MemoModal({ onSave, onClose }) {
  const [content, setContent] = useState("");
  const [author, setAuthor] = useState("");
  return (
    <Modal title="메모 추가" onClose={onClose} width={420}>
      <FG label="작성자"><TF value={author} onChange={setAuthor} placeholder="예: 박OO 팀장" /></FG>
      <FG label="메모 내용">
        <textarea value={content} onChange={e => setContent(e.target.value)} rows={4}
          placeholder="강사에 대한 내부 메모를 작성해줘..."
          style={{ width: "100%", padding: "9px 11px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 13, resize: "vertical", fontFamily: "inherit", boxSizing: "border-box", outline: "none" }} />
      </FG>
      <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", paddingTop: 8, borderTop: "1px solid #EEE" }}>
        <button onClick={onClose} style={{ padding: "9px 20px", border: "1px solid #DDD", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 13 }}>취소</button>
        <button onClick={() => {
          if (!content.trim() || !author.trim()) return alert("작성자와 내용을 입력해줘!");
          onSave({ content, author });
        }} style={{ padding: "9px 22px", background: "#C9873A", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 13, fontWeight: 600 }}>저장</button>
      </div>
    </Modal>
  );
}

function BulkUploadModal({ onSave, onClose }) {
  const [step, setStep] = useState("upload");
  const [rows, setRows] = useState([]);
  const [error, setError] = useState("");
  const fileRef = useRef();

  const COLS = ["이름*","소속","직위","담당과목","연락처","이메일","티처빌ID","활동명","학교급","태그(쉼표구분)","소속모임(쉼표구분)"];
  const EXAMPLE = ["홍길동","서울 강남초등학교","교사","수학","010-0000-0000","hong@school.kr","hong_math","수학선생","초등","수학,STEAM,창의교육","수학교사모임,STEAM연구회"];

  const downloadTemplate = () => {
    const ws = XLSX.utils.aoa_to_sheet([COLS, EXAMPLE]);
    ws["!cols"] = COLS.map((c, i) => ({ wch: i === 0 ? 10 : i === 1 ? 22 : 14 }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "티처위키양식");
    XLSX.writeFile(wb, "티처위키_일괄등록양식.xlsx");
  };

  const parseFile = (file) => {
    setError("");
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
        if (data.length < 2) { setError("데이터 행이 없어. 양식을 확인해줘."); return; }
        const headers = data[0].map(h => String(h).trim());
        const nameIdx = headers.findIndex(h => h.includes("이름"));
        if (nameIdx === -1) { setError("'이름' 열을 찾을 수 없어. 양식을 확인해줘."); return; }
        const parsed = data.slice(1).filter(r => r[nameIdx]?.toString().trim()).map((r, i) => {
          const g = (label) => {
            const idx = headers.findIndex(h => h.includes(label));
            return idx >= 0 ? String(r[idx] || "").trim() : "";
          };
          const splitComma = (s) => s ? s.split(/[,，、]/).map(x => x.trim()).filter(Boolean) : [];
          const level = g("학교급");
          return {
            id: `bulk_${Date.now()}_${i}`,
            name: g("이름"), affiliation: g("소속"), position: g("직위"),
            subject: g("담당과목"), contact: g("연락처"), email: g("이메일"),
            teachervilId: g("티처빌"), activityName: g("활동명"),
            schoolLevel: SCHOOL_LEVELS.includes(level) ? level : "기타",
            tags: splitComma(g("태그")), communities: splitComma(g("소속모임")),
            photo: null, mediaAppearances: [], lectureHistory: [], memos: [],
            createdAt: new Date().toISOString().slice(0,10),
            updatedAt: new Date().toISOString().slice(0,10)
          };
        });
        if (parsed.length === 0) { setError("유효한 데이터가 없어."); return; }
        setRows(parsed); setStep("preview");
      } catch (err) {
        setError("파일을 읽는 중 오류가 발생했어. 엑셀 파일(.xlsx, .xls)인지 확인해줘.");
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) parseFile(file);
  };

  const levelColor = (lv) => {
    const c = LEVEL_CFG[lv] || LEVEL_CFG["기타"];
    return <span style={{ fontSize: 10, padding: "1px 7px", background: c.bg, color: c.color, border: `1px solid ${c.border}`, borderRadius: 3, fontWeight: 600 }}>{lv}</span>;
  };

  return (
    <Modal title="엑셀 일괄 등록" onClose={onClose} width={680}>
      {step === "upload" && (
        <>
          <div style={{ background: "#EEF0F8", border: "1px solid #CDD0E0", borderRadius: 6, padding: "13px 16px", marginBottom: 16, display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12 }}>
            <div>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2744", marginBottom: 3 }}>등록 양식 다운로드</div>
              <div style={{ fontSize: 12, color: "#666" }}>양식에 맞게 작성 후 업로드해줘. 이름* 열은 필수야.</div>
            </div>
            <button onClick={downloadTemplate} style={{ padding: "8px 16px", background: "#1A2744", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 12, fontWeight: 600, whiteSpace: "nowrap", flexShrink: 0 }}>양식 다운로드</button>
          </div>
          <div
            onDrop={handleDrop} onDragOver={e => e.preventDefault()}
            onClick={() => fileRef.current.click()}
            style={{ border: "2px dashed #CDD0E0", borderRadius: 8, padding: "48px 24px", textAlign: "center", cursor: "pointer", background: "#FAFAF6" }}>
            <div style={{ fontSize: 32, color: "#CCC", marginBottom: 12 }}>↑</div>
            <div style={{ fontSize: 14, fontWeight: 600, color: "#1A2744", marginBottom: 6 }}>엑셀 파일을 여기에 드래그하거나 클릭해줘</div>
            <div style={{ fontSize: 12, color: "#AAA" }}>xlsx, xls 파일 지원</div>
          </div>
          <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={e => e.target.files?.[0] && parseFile(e.target.files[0])} style={{ display: "none" }} />
          {error && <div style={{ marginTop: 10, padding: "10px 14px", background: "#FFEBEE", color: "#B71C1C", borderRadius: 4, fontSize: 13 }}>{error}</div>}
          <div style={{ marginTop: 16, fontSize: 11, color: "#BBB" }}>입력 가능 열: {COLS.join(" · ")}</div>
        </>
      )}

      {step === "preview" && (
        <>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
            <div style={{ fontSize: 13, color: "#1A2744" }}>총 <b>{rows.length}명</b> 인식됨. 내용을 확인하고 등록해줘.</div>
            <button onClick={() => { setRows([]); setStep("upload"); }} style={{ fontSize: 12, color: "#888", background: "none", border: "none", cursor: "pointer", textDecoration: "underline" }}>다시 업로드</button>
          </div>
          <div style={{ overflowX: "auto", border: "1px solid #EEE", borderRadius: 6 }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
              <thead>
                <tr style={{ background: "#F5F4EF" }}>
                  {["이름","소속","과목","학교급","활동명","태그"].map(h => (
                    <th key={h} style={{ padding: "8px 10px", textAlign: "left", borderBottom: "1px solid #DDD8C4", color: "#555", fontWeight: 600, whiteSpace: "nowrap" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rows.map((r, i) => (
                  <tr key={r.id} style={{ borderBottom: "1px solid #EEEBE3", background: i % 2 ? "#FAFAF6" : "white" }}>
                    <td style={{ padding: "8px 10px", fontWeight: 600, color: "#1A2744", whiteSpace: "nowrap" }}>{r.name}</td>
                    <td style={{ padding: "8px 10px", color: "#555", maxWidth: 160, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.affiliation || "—"}</td>
                    <td style={{ padding: "8px 10px", color: "#555", whiteSpace: "nowrap" }}>{r.subject || "—"}</td>
                    <td style={{ padding: "8px 10px", whiteSpace: "nowrap" }}>{levelColor(r.schoolLevel)}</td>
                    <td style={{ padding: "8px 10px", color: "#555", whiteSpace: "nowrap" }}>{r.activityName || "—"}</td>
                    <td style={{ padding: "8px 10px", color: "#555" }}>{r.tags.slice(0,3).join(", ") || "—"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", paddingTop: 14, borderTop: "1px solid #EEE", marginTop: 14 }}>
            <button onClick={onClose} style={{ padding: "9px 20px", border: "1px solid #DDD", borderRadius: 4, background: "white", cursor: "pointer", fontSize: 13 }}>취소</button>
            <button onClick={() => onSave(rows)} style={{ padding: "9px 22px", background: "#1A2744", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 13, fontWeight: 600 }}>{rows.length}명 일괄 등록</button>
          </div>
        </>
      )}
    </Modal>
  );
}

export default function TeacherWiki() {
  const [teachers, setTeachers] = useState(INITIAL_TEACHERS);
  const [selectedId, setSelectedId] = useState(INITIAL_TEACHERS[0].id);
  const [query, setQuery] = useState("");
  const [modal, setModal] = useState(null);
  const [ready, setReady] = useState(false);

  useEffect(() => {
    try {
      const saved = localStorage.getItem("tw-teachers");
      if (saved) {
        const d = JSON.parse(saved);
        if (Array.isArray(d) && d.length > 0) { setTeachers(d); setSelectedId(d[0].id); }
      }
    } catch (err) {}
    setReady(true);
  }, []);

  const persist = (data) => { try { localStorage.setItem("tw-teachers", JSON.stringify(data)); } catch (err) {} };
  const update = (data) => { setTeachers(data); persist(data); };

  const teacher = teachers.find(t => t.id === selectedId);
  const filtered = teachers.filter(t => {
    if (!query) return true;
    const q = query.toLowerCase();
    return t.name.includes(q) || t.affiliation.includes(q) || t.subject.includes(q) ||
      t.tags.some(x => x.includes(q)) || (t.activityName && t.activityName.includes(q)) ||
      (t.teachervilId && t.teachervilId.includes(q));
  });

  const saveTeacher = (data) => {
    let updated;
    if (modal === "edit" && teacher) {
      updated = teachers.map(t => t.id === teacher.id ? { ...t, ...data, updatedAt: new Date().toISOString().slice(0,10) } : t);
    } else {
      const n = { ...data, id: `t${Date.now()}`, lectureHistory: [], memos: [], mediaAppearances: [], createdAt: new Date().toISOString().slice(0,10), updatedAt: new Date().toISOString().slice(0,10) };
      updated = [...teachers, n];
      setSelectedId(n.id);
    }
    update(updated); setModal(null);
  };

  const saveMemo = ({ content, author }) => {
    const now = new Date().toISOString().slice(0,10);
    const memo = { id: `m${Date.now()}`, content, author, date: now };
    const updated = teachers.map(t => t.id === teacher.id ? { ...t, memos: [memo, ...t.memos], updatedAt: now } : t);
    update(updated); setModal(null);
  };

  const saveBulkTeachers = (newRows) => {
    const updated = [...teachers, ...newRows];
    update(updated);
    setSelectedId(newRows[0]?.id || selectedId);
    setModal(null);
    alert(`${newRows.length}명이 등록됐어!`);
  };

  const deleteTeacher = () => {
    const updated = teachers.filter(t => t.id !== teacher.id);
    update(updated); setSelectedId(updated[0]?.id || null);
  };

  if (!ready) return <div style={{ padding: 40, textAlign: "center", color: "#AAA", fontFamily: "sans-serif" }}>불러오는 중...</div>;

  return (
    <div style={{ fontFamily: "'Noto Sans KR', sans-serif", height: "100vh", background: "#F5F4EF", display: "flex", flexDirection: "column", position: "relative", overflow: "hidden" }}>
      <header style={{ background: "#1A2744", padding: "0 20px", height: 54, display: "flex", alignItems: "center", gap: 20, flexShrink: 0, zIndex: 10 }}>
        <div style={{ fontFamily: "'Noto Sans KR', sans-serif", fontSize: 20, fontWeight: 700, color: "white", letterSpacing: -0.5 }}>
          <span style={{ color: "#C9873A" }}>티처</span>위키
        </div>
        <span style={{ fontSize: 11, color: "rgba(255,255,255,0.3)", borderLeft: "1px solid rgba(255,255,255,0.15)", paddingLeft: 16, letterSpacing: 0.5 }}>TEACHERVILL INTERNAL</span>
        <div style={{ marginLeft: "auto", display: "flex", gap: 8 }}>
          <button onClick={() => setModal("bulk")} style={{ padding: "7px 14px", background: "rgba(255,255,255,0.12)", color: "white", border: "1px solid rgba(255,255,255,0.25)", borderRadius: 4, cursor: "pointer", fontSize: 12 }}>엑셀 일괄 등록</button>
          <button onClick={() => setModal("add")} style={{ padding: "7px 16px", background: "#C9873A", color: "white", border: "none", borderRadius: 4, cursor: "pointer", fontSize: 13, fontWeight: 600 }}>+ 교사 등록</button>
        </div>
      </header>

      <div style={{ display: "flex", flex: 1, minHeight: 0 }}>
        <aside style={{ width: 248, background: "white", borderRight: "1px solid #DDD8C4", display: "flex", flexDirection: "column", flexShrink: 0 }}>
          <div style={{ padding: "10px 10px 8px", borderBottom: "1px solid #EEE" }}>
            <input value={query} onChange={e => setQuery(e.target.value)} placeholder="이름, 과목, 태그 검색..."
              style={{ width: "100%", padding: "8px 10px", border: "1px solid #DDD8C4", borderRadius: 4, fontSize: 12, background: "#FAFAF6", outline: "none", boxSizing: "border-box", fontFamily: "inherit" }} />
          </div>
          <div style={{ padding: "5px 14px", fontSize: 11, color: "#AAA", borderBottom: "1px solid #EEE", background: "#FAFAF6" }}>
            전체 {teachers.length}명{query ? ` · 검색 ${filtered.length}명` : ""}
          </div>
          <div style={{ overflowY: "auto", flex: 1 }}>
            {filtered.length === 0
              ? <div style={{ padding: 24, textAlign: "center", color: "#BBB", fontSize: 13 }}>검색 결과 없음</div>
              : filtered.map(t => <ListItem key={t.id} teacher={t} selected={t.id === selectedId} onClick={() => setSelectedId(t.id)} />)
            }
          </div>
        </aside>

        <main style={{ flex: 1, overflowY: "auto", padding: "30px 36px" }}>
          {teacher
            ? <TeacherDetail teacher={teacher} onEdit={() => setModal("edit")} onAddMemo={() => setModal("memo")} onDelete={deleteTeacher} />
            : <div style={{ textAlign: "center", color: "#BBB", marginTop: 80, fontSize: 15 }}>교사를 선택하거나 새로 등록해줘</div>
          }
        </main>
      </div>

      {modal === "bulk" && (
        <BulkUploadModal onSave={saveBulkTeachers} onClose={() => setModal(null)} />
      )}
      {(modal === "add" || modal === "edit") && (
        <AddEditModal teacher={modal === "edit" ? teacher : null} onSave={saveTeacher} onClose={() => setModal(null)} />
      )}
      {modal === "memo" && teacher && (
        <MemoModal onSave={saveMemo} onClose={() => setModal(null)} />
      )}
    </div>
  );
}

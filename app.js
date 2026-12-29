const $ = id => document.getElementById(id);
const norm = s => s.normalize("NFKC").toLowerCase().replace(/\s/g, "");
let songs = [], list = [], active, page = 0;
const picked = () => list.some(song => song === active);
const remaining = song => song.slides.filter((_, i) => !song.hidden.has(i));
const size = line => Number($(Array.from(norm(line)).length >= 7 ? "long" : "normal").value);
const font = () => $("font").value === "맑은 고딕" ? "Malgun Gothic" : $("font").value;

function button(label, action, hint, style = "") {
  const el = document.createElement("button");
  el.textContent = label;
  el.title = hint;
  el.setAttribute("aria-label", hint);
  el.className = style;
  el.onclick = action;
  return el;
}

function select(song, index = 0) {
  active = song;
  page = index;
  render();
}

function add(song) {
  const copy = {...song, slides: [...song.slides], hidden: new Set()};
  list.push(copy);
  select(copy);
  $("order").lastChild.scrollIntoView({block:"nearest"});
}

function move(i, direction) {
  const to = i + direction;
  if (to < 0 || to >= list.length) return;
  const song = list.splice(i, 1)[0];
  list.splice(to, 0, song);
  select(song);
}

function row(song, i) {
  const el = document.createElement("div");
  el.className = "row" + (song === active ? " selected" : "");
  const title = button((i >= 0 ? (i+1) + ". " : "") + song.title, () => select(song), song.title, "title");
  const meta = document.createElement("em");
  meta.textContent = song.song_id + "  ·  " + remaining(song).length + "장";
  title.append(meta);
  el.append(title);
  if (i < 0) {
    el.append(button("편집", () => editSong(song), song.title + " 편집"),button("+", () => add(song), song.title + " 추가"));
  } else {
    const up = button("↑", () => move(i,-1), "위로 이동");
    const down = button("↓", () => move(i,1), "아래로 이동");
    up.disabled = i === 0;
    down.disabled = i === list.length-1;
    el.append(up, down, button("×", () => {
      list.splice(i,1);
      select(list[Math.min(i,list.length-1)] || songs.find(s => s.song_id === song.song_id));
    }, "콘티에서 삭제"));
  }
  return el;
}

function search() {
  const q = norm($("search").value);
  const found = songs.filter(s => s.keys.some(k => k.includes(q)));
  $("count").textContent = found.length.toLocaleString("ko-KR") + "곡";
  $("library").replaceChildren(...found.map(s => row(s,-1)));
  if (!found.length) $("library").textContent = "검색 결과가 없습니다.";
  $("library").scrollTop = 0;
}

function render() {
  $("order").replaceChildren(...list.map(row));
  $("total").textContent = list.length + "곡";
  const blanks = $("gap").checked ? Math.max(0,list.length-1) : 0;
  const count = list.reduce((n,s) => n + remaining(s).length, blanks);
  $("download").disabled = !list.length;
  $("summary").textContent = list.length ? "총 " + count + "장 · 곡 사이 빈 화면 " + blanks + "장" : "곡 목록에서 + 버튼을 눌러 추가하세요.";
  for (const el of $("library").children) {
    el.classList.toggle("selected", el.firstChild.title === active.title && !picked());
  }
  preview();
}

function preview() {
  const screen = $("screen");
  screen.replaceChildren();
  screen.style.background = $("bg").value;
  screen.style.color = $("ink").value;
  screen.style.fontFamily = font() + ", 맑은 고딕, sans-serif";
  for (const line of active.slides[page].split("\n")) {
    const div = document.createElement("div");
    div.style.fontSize = size(line)/7.2 + "cqw";
    div.textContent = line;
    screen.append(div);
  }
  $("info").textContent = active.title + " · " + active.song_id;
  $("page").textContent = (page+1) + " / " + active.slides.length;
  $("prev").disabled = page === 0;
  $("next").disabled = page === active.slides.length - 1;
  const tools = $("tools");
  tools.replaceChildren();
  if (!picked()) {
    tools.append(button("+ 콘티에 추가", () => add(active), "콘티에 추가"));
  } else {
    const excluded = active.hidden.has(page);
    const toggle = button(excluded ? "다시 포함" : "이 장 제외", () => {
      if (excluded) active.hidden.delete(page);
      else active.hidden.add(page);
      render();
    }, "현재 슬라이드 포함 전환");
    toggle.disabled = !excluded && remaining(active).length === 1;
    const merge = button("다음 장과 합치기", () => {
      active.slides.splice(page, 2, active.slides[page] + "\n" + active.slides[page+1]);
      active.hidden = new Set([...active.hidden].map(i => i > page ? i-1 : i));
      render();
    }, "다음 장과 합치기");
    merge.disabled = excluded || active.hidden.has(page+1) || page+1 >= active.slides.length;
    tools.append(toggle, merge, button("원래대로", () => {
      active.slides = [...songs.find(s => s.song_id === active.song_id).slides];
      active.hidden.clear();
      select(active);
    }, "이 곡의 편집 초기화"));
  }
  $("pages").replaceChildren(...active.slides.map((s,i) => button(
    (i+1) + (active.hidden.has(i) ? " (제외) " : "   ") + s,
    () => {page=i; preview()}, (i+1)+"장 보기",
    (i===page ? "selected " : "") + (active.hidden.has(i) ? "off" : "")
  )));
}

async function download() {
  const btn = $("download");
  btn.disabled = true;
  btn.textContent = "PPT 생성 중…";
  try {
    const ppt = new PptxGenJS();
    ppt.layout = "LAYOUT_4x3";
    const background = {color:$("bg").value.slice(1)};
    list.forEach((song,i) => {
      if (i && $("gap").checked) ppt.addSlide().background = background;
      remaining(song).forEach((s,n) => {
        const slide = ppt.addSlide();
        slide.background = background;
        const runs = s.split("\n").map(line => ({
          text:line, options:{fontSize:size(line), breakLine:true}
        }));
        slide.addText(runs, {
          x:0, y:188595/914400, w:10, h:6553200/914400,
          margin:[3.6,7.2,3.6,7.2], fontFace:font(), bold:true,
          align:"center", valign:"middle", color:$("ink").value.slice(1),
          paraSpaceAfter:0, paraSpaceBefore:0, lang:"ko-KR"
        });
        if (!n) slide.addNotes([song.title,...song.aliases.map(a=>"("+a+")")].join(""));
      });
    });
    const name = $("name").value.trim().replace(/[\\/:*?"<>|]/g,"_") || "찬양";
    await ppt.writeFile({fileName:name+".pptx"});
  } catch (e) {
    alert("PPT 저장 실패: "+e.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "↓　PPT 다운로드";
  }
}

function searchable(s) {
  return {...s,hidden:new Set(),keys:[s.song_id,s.title,...s.aliases,s.slides.join("")].map(norm)};
}

async function rpc(method, body = {}) {
  const base = PROJECT_URL.trim().replace(/\/+$/, "");
  const key = PUBLISHABLE_KEY.trim();
  if (!/^https:\/\/[a-z0-9-]+\.supabase\.co$/.test(base) || !/^sb_publishable_[\w-]+$/.test(key)) {
    throw Error("config.js에 Supabase 프로젝트 주소와 공개 키를 입력하세요.");
  }
  const response = await fetch(base + "/rest/v1/rpc/" + method, {
    method:"POST", headers:{apikey:key,"Content-Type":"application/json"},body:JSON.stringify(body)
  });
  const result = await response.json();
  if (result?.message === "song_conflict") {
    throw Error("다른 기기에서 먼저 수정했습니다. 입력 내용을 복사한 뒤 새로고침하세요.");
  }
  if (!response.ok) throw Error("저장소 연결 오류 " + response.status + " · Supabase 설정과 입력을 확인하세요.");
  return result;
}

function editSong(song) {
  $("heading").textContent = song ? "곡 수정 · "+song.song_id : "새 곡 추가";
  $("songTitle").value = song?.title || "";
  $("alias").value = song?.aliases.join(" | ") || "";
  $("lyrics").value = song?.slides.join("\n\n") || "";
  $("message").textContent = "";
  $("cancel").onclick = () => $("editor").close();
  $("songForm").onsubmit = async event => {
    event.preventDefault();
    const title = $("songTitle").value.trim();
    const lyrics = $("lyrics").value.trim();
    if (!title || !lyrics) {
      $("message").textContent = "곡명과 가사를 입력하세요.";
      return;
    }
    const data = {
      song_id:song?.song_id, version:song?.version || 0, title,
      aliases:$("alias").value.split("|").map(a=>a.trim()).filter(Boolean),
      slides:lyrics.split(/\n(?:[^\S\n]*\n)+/)
    };
    $("save").disabled = $("cancel").disabled = true;
    try {
      const saved = searchable(await rpc("worship_save", {payload:data}));
      if (song) songs[songs.indexOf(song)] = saved;
      else songs.unshift(saved);
      list = list.map(entry => entry.song_id===saved.song_id ? {...saved,slides:[...saved.slides],hidden:new Set()} : entry);
      $("search").value = saved.song_id;
      search();
      select(saved);
      $("editor").close();
      $("notice").textContent = saved.song_id+" 저장 완료";
    } catch(e) {
      $("message").textContent = e.message;
    } finally {
      $("save").disabled = $("cancel").disabled = false;
    }
  };
  $("editor").showModal();
}

async function start() {
  songs = (await rpc("worship_catalog")).map(searchable);
  if (!songs.length) throw Error("Supabase에 초기 곡을 등록하세요.");
  $("newSong").disabled = false;
  $("newSong").onclick = () => editSong();
  $("search").oninput = search;
  $("settings").onclick = () => $("options").showModal();
  $("options").onclose = render;
  $("download").onclick = download;
  $("prev").onclick = () => { page--; preview(); };
  $("next").onclick = () => { page++; preview(); };
  search();
  select(songs[0]);
}
start().catch(e => { $("library").textContent = "곡 목록을 열 수 없습니다. " + e.message; });

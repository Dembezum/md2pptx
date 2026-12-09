"use strict";
const $ = id => document.getElementById(id);
const source = $("source"), theme = $("theme"), ratio = $("ratio");
const example = [
  "# Managed Linux", "", "Technical overview - Management, Security & UX", "",
  "## One platform", "", "- Central configuration", "- Security as code", "- Approved software", "",
  "> Standardise the environment, preserve flexibility.", "",
  "## Architecture", "", "```mermaid", "flowchart LR", '    A["Git"] --> B["NixOS"]', '    B --> C["Linux client"]', "```", "",
  "## Developer workflow", "", "| Command | Purpose |", "| --- | --- |", "| just run | Run the application |", "| just check | Quality checks |", "",
  "## Getting started", "", "```bash", "nix develop", "just check", "```", "",
  "## Takeaway", "", "> [!IMPORTANT]", "> This presentation is generated from Markdown.", ""
].join("\n");
const palettes = {
  professional: ["#F5F7FA","#102238","#267CA3","#102238"],
  technical: ["#131B24","#E2EDF5","#52D6BA","#10151C"],
  academic: ["#F7F4EE","#333333","#79434F","#49303A"],
  minimal: ["#FFFFFF","#161616","#555555","#161616"]
};
const snippets = {
  heading: "\n## New slide\n\n",
  list: "\n- First point\n- Second point\n",
  quote: "\n> [!IMPORTANT]\n> Key takeaway.\n",
  table: "\n| Column | Value |\n| --- | --- |\n| Example | Text |\n",
  code: "\n```bash\njust check\n```\n",
  diagram: '\n```mermaid\nflowchart LR\n    A["Start"] --> B["End"]\n```\n'
};
let deck = [], active = 0;
function parseSlides(text) {
  const result = [];
  let slide = {title:"",level:2,lines:[]}, fence = null, notes = false;
  function flush() {
    if (slide.title || slide.lines.some(l=>l.trim())) result.push(slide);
    slide = {title:"",level:2,lines:[]};
  }
  for (const line of text.split(/\r?\n/)) {
    if (!fence && /^\s*:::\s+notes\s*$/.test(line)) { notes = true; continue; }
    if (notes) { if (/^\s*:::\s*$/.test(line)) notes=false; continue; }
    const marker = line.match(/^\s*(`{3,}|~{3,})/);
    if (marker) {
      if (!fence) fence=marker[1][0];
      else if (fence===marker[1][0]) fence=null;
      slide.lines.push(line); continue;
    }
    const heading = !fence && line.match(/^(#{1,2})\s+(.+)$/);
    if (heading) { flush(); slide.title=heading[2].replace(/\s+\{[^}]*\}\s*$/,""); slide.level=heading[1].length; }
    else if (!fence && /^\s*(---|\*\*\*)\s*$/.test(line)) flush();
    else slide.lines.push(line);
  }
  flush(); return result;
}
function el(tag, text, parent) {
  const node=document.createElement(tag); if (text!==null) node.textContent=text;
  if (parent) parent.append(node); return node;
}
function draw() {
  deck=parseSlides(source.value); active=Math.max(0,Math.min(active,deck.length-1));
  const preview=$("preview"); preview.replaceChildren();
  const colors=palettes[theme.value];
  ["bg","fg","accent","cover"].forEach((key,i)=>preview.style.setProperty("--slide-"+key,colors[i]));
  preview.style.aspectRatio=ratio.value.replace(":","/");
  const slide=deck[active];
  preview.classList.toggle("cover",!!slide && slide.level===1);
  if (!slide) el("h3","Start writing Markdown",preview);
  else {
    el("h3",slide.title || "Untitled",preview);
    let list=null;
    for(let i=0;i<slide.lines.length;i++){
      const line=slide.lines[i].trim(); if(!line){list=null;continue;}
      if(/^(```|~~~)/.test(line)){
        const code=[]; const mermaid=line.includes("mermaid");
        while(++i<slide.lines.length && !/^(\s*)(```|~~~)/.test(slide.lines[i])) code.push(slide.lines[i]);
        if(mermaid){const d=el("div","Mermaid diagram · rendered on export",preview);d.className="diagram";}
        else el("pre",code.join("\n"),preview);
      }else if(/^[-*+]\s|^\d+\.\s/.test(line)){
        const tag=/^\d/.test(line)?"ol":"ul";
        if(!list||list.tagName.toLowerCase()!==tag)list=el(tag,null,preview);
        el("li",line.replace(/^([-*+]|\d+\.)\s+/,""),list);
      }else if(line.startsWith(">")){
        list=null;const lines=[line.replace(/^>\s*/,"")];
        while(i+1<slide.lines.length && /^\s*>/.test(slide.lines[i+1]))lines.push(slide.lines[++i].replace(/^\s*>\s*/,""));
        el("blockquote",lines.join(" "),preview);
      }else if(line.startsWith("|")){
        list=null; const table=el("table",null,preview);let first=true;
        do{
          const cells=slide.lines[i].trim().replace(/^\||\|$/g,"").split("|");
          if(!cells.every(v=>/^\s*:?-+:?\s*$/.test(v))){
            const row=el("tr",null,table);cells.forEach(v=>el(first?"th":"td",v.trim(),row));first=false;
          }
          i++;
        }while(i<slide.lines.length&&slide.lines[i].trim().startsWith("|"));i--;
      }else{list=null;el("p",line,preview);}
    }
  }
  $("counts").textContent=deck.length+" slides · "+source.value.length+" characters";
  $("position").textContent=deck.length?(active+1)+" / "+deck.length:"0 / 0";
  $("prev").disabled=active===0;$("next").disabled=active>=deck.length-1;
  $("export").disabled=!deck.length||exporting;
  const thumbs=$("slides");thumbs.replaceChildren();
  deck.forEach((s,i)=>{const b=el("button",null,thumbs);b.className="thumb"+(i===active?" active":"");el("small",String(i+1).padStart(2,"0"),b);el("span",s.title||"Untitled",b);b.onclick=()=>{active=i;draw();};});
}
let exporting=false;
function status(message){$("status").textContent=message;}
function download(blob,name){const url=URL.createObjectURL(blob);const a=el("a",null,document.body);a.href=url;a.download=name;a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);}
function filename(){return $("filename").value.trim().replace(/[^\w.-]/g,"-").replace(/\.(pptx|md)$/i,"")||"presentation";}
$("open").onclick=()=>$("file").click();
$("file").onchange=async()=>{const f=$("file").files[0];if(!f)return;if(f.size>1000000){status("File exceeds 1 MB.");return;}source.value=await f.text();$("filename").value=f.name.replace(/\.[^.]+$/,"");active=0;draw();status("Opened "+f.name);$("file").value="";};
$("save").onclick=()=>download(new Blob([source.value],{type:"text/markdown"}),filename()+".md");
$("example").onclick=()=>{if(source.value!==example&&!confirm("Replace the current Markdown with the example?"))return;source.value=example;active=0;draw();};
$("prev").onclick=()=>{active--;draw();};$("next").onclick=()=>{active++;draw();};
document.querySelectorAll("[data-insert]").forEach(b=>b.onclick=()=>{source.setRangeText(snippets[b.dataset.insert],source.selectionStart,source.selectionEnd,"end");source.focus();draw();});
[source,theme,ratio].forEach(node=>node.addEventListener("input",draw));
$("export").onclick=async()=>{
  exporting=true;draw();status("Rendering PowerPoint…");
  try{
    const response=await fetch("/convert",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({markdown:source.value,theme:theme.value,ratio:ratio.value})});
    if(!response.ok){const data=await response.json();throw Error(data.error||"Conversion failed.");}
    download(await response.blob(),filename()+".pptx");status("PowerPoint exported.");
  }catch(error){status(error.message);}finally{exporting=false;draw();}
};
source.value=example;draw();

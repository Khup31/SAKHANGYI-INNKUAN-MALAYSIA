function exportToExcel(){

    //Get member data
    const members = JSON.parse(localStorage.getItem("members") || "[]");
    
    if (members.length === 0) {
        alert("No member dsta available!");
        return;
    }

    //Create a new workbook
    const worksheet = XLSX.utiils.book_append-sheet(
        workbook,
        worksheet,
        "Member List"
    );

    //Download  Excel File
    XLSX.writeFile(
        workbook,
        "SAKHANGYI_IINNKUAN_MALAYSIA_Member_List.xlsx"
    );

}



const $=id=>document.getElementById(id);
const read=(key)=>{try{return JSON.parse(localStorage.getItem(key)||"[]")}catch{return []}};
const write=(key,data)=>localStorage.setItem(key,JSON.stringify(data));
let members=read("si_members"),posts=read("si_posts"),photos=read("si_photos"),pendingPhoto="";
const today=new Date();$("today").textContent=today.toLocaleDateString(undefined,{weekday:"long",year:"numeric",month:"long",day:"numeric"});$("year").textContent=today.getFullYear();
function toast(msg){let t=$("toast");t.textContent=msg;t.classList.add("show");setTimeout(()=>t.classList.remove("show"),2300)}
function esc(s=""){return String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function page(name){document.querySelectorAll(".page").forEach(p=>p.classList.toggle("show",p.id===name));document.querySelectorAll(".nav").forEach(n=>n.classList.toggle("active",n.dataset.page===name));$("page-title").textContent=({dashboard:"Dashboard",posts:"Post Text",photos:"Photo Gallery","member-form":"Member Form",members:"Member Data"})[name];if(name==="members")renderMembers();if(name==="dashboard")renderDashboard()}
document.querySelectorAll(".nav").forEach(b=>b.onclick=()=>page(b.dataset.page));document.querySelectorAll("[data-go]").forEach(b=>b.onclick=()=>page(b.dataset.go));
function renderDashboard(){$("total-members").textContent=members.length;$("innkuan-count").textContent=members.filter(m=>m.type==="INNKUAN").length;$("single-count").textContent=members.filter(m=>m.type==="SINGLE").length;$("post-count").textContent=posts.length;let recent=members.slice(-5).reverse();$("recent-members").innerHTML=recent.length?`<div class="table-wrap"><table><thead><tr><th>Member</th><th>SIM NO</th><th>Type</th><th>Phone</th></tr></thead><tbody>${recent.map(m=>`<tr><td>${esc(m.min)}</td><td>${esc(m.sim)}</td><td>${esc(m.type)}</td><td>${esc(m.phone)}</td></tr>`).join("")}</tbody></table></div>`:'<div class="empty">No members registered yet.</div>'}
function resetMember(){$("member-form-el").reset();$("edit-id").value="";$("form-heading").textContent="Member Registration";pendingPhoto="";$("photo-preview").classList.add("hidden")}
$("reset-member").onclick=resetMember;
$("member-photo").onchange=e=>{let f=e.target.files[0];if(!f)return;if(f.size>1500000){toast("Please choose an image under 1.5 MB.");e.target.value="";return}let r=new FileReader();r.onload=()=>{pendingPhoto=r.result;$("photo-preview").src=pendingPhoto;$("photo-preview").classList.remove("hidden")};r.readAsDataURL(f)};
$("member-form-el").onsubmit=e=>{e.preventDefault();let id=$("edit-id").value||String(Date.now());let old=members.find(m=>m.id===id);let m={id,sim:$("sim").value.trim(),min:$("min").value.trim(),pamin:$("pamin").value.trim(),numin:$("numin").value.trim(),pawlpi:$("pawlpi").value.trim(),behmin:$("behmin").value.trim(),phone:$("phone").value.trim(),type:$("type").value,amount:$("amount").value,sumsang:$("sumsang").value.trim(),photo:pendingPhoto||old?.photo||"",updated:new Date().toISOString()};members=old?members.map(x=>x.id===id?m:x):[...members,m];write("si_members",members);resetMember();renderDashboard();renderMembers();toast(old?"Member updated.":"Member saved successfully.");page("members")};
function renderMembers(){let q=$("search").value.toLowerCase(),filter=$("filter-type").value;let list=members.filter(m=>(!filter||m.type===filter)&&Object.values(m).some(v=>String(v||"").toLowerCase().includes(q)));$("member-rows").innerHTML=list.map(m=>`<tr><td>${m.photo?`<img src="${m.photo}" alt="">`:"—"}</td><td>${esc(m.sim)}</td><td><b>${esc(m.min)}</b></td><td>${esc(m.phone)}</td><td>${esc(m.type)}</td><td>RM ${esc(m.amount)}</td><td><div class="mini-actions"><button onclick="editMember('${m.id}')">Edit</button><button onclick="deleteMember('${m.id}')">Delete</button></div></td></tr>`).join("");$("member-empty").style.display=list.length?"none":"block"}
$("search").oninput=renderMembers;$("filter-type").onchange=renderMembers;
window.editMember=id=>{let m=members.find(x=>x.id===id);if(!m)return;page("member-form");$("edit-id").value=m.id;for(let k of ["sim","min","pamin","numin","pawlpi","behmin","phone","type","amount","sumsang"])$(k).value=m[k]||"";pendingPhoto=m.photo||"";if(pendingPhoto){$("photo-preview").src=pendingPhoto;$("photo-preview").classList.remove("hidden")}$("form-heading").textContent="Edit Member";window.scrollTo(0,0)};
window.deleteMember=id=>{let m=members.find(x=>x.id===id);if(!m||!confirm(`Delete member "${m.min}"? This cannot be undone.`))return;members=members.filter(x=>x.id!==id);write("si_members",members);renderMembers();renderDashboard();toast("Member deleted.")};
$("export-btn").onclick=()=>{if(!members.length){toast("There are no members to export.");return}let cols=["sim","min","pamin","numin","pawlpi","behmin","phone","type","amount","sumsang"];let csv=[cols.join(","),...members.map(m=>cols.map(k=>'"'+String(m[k]??"").replace(/"/g,'""')+'"').join(","))].join("\r\n");let a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+csv],{type:"text/csv;charset=utf-8"}));a.download="sakhangyi-members.csv";a.click();URL.revokeObjectURL(a.href)};
$("post-form").onsubmit=e=>{e.preventDefault();let id=$("post-id").value||String(Date.now()),old=posts.find(p=>p.id===id),p={id,title:$("post-title").value.trim(),body:$("post-body").value.trim(),date:new Date().toISOString()};posts=old?posts.map(x=>x.id===id?p:x):[p,...posts];write("si_posts",posts);$("post-form").reset();$("post-id").value="";renderPosts();renderDashboard();toast(old?"Post updated.":"Post published.")};
$("post-clear").onclick=()=>{$("post-form").reset();$("post-id").value=""};
function renderPosts(){$("post-list").classList.toggle("empty",!posts.length);$("post-list").innerHTML=posts.length?posts.map(p=>`<article class="post-card"><h4>${esc(p.title)}</h4><p>${esc(p.body)}</p><div class="post-meta">${new Date(p.date).toLocaleString()}</div><div class="actions"><button class="outline" onclick="editPost('${p.id}')">Edit</button><button class="outline" onclick="deletePost('${p.id}')">Delete</button></div></article>`).join(""):"No posts yet."}
window.editPost=id=>{let p=posts.find(x=>x.id===id);if(!p)return;$("post-id").value=p.id;$("post-title").value=p.title;$("post-body").value=p.body;window.scrollTo(0,0)};
window.deletePost=id=>{if(!confirm("Delete this post?"))return;posts=posts.filter(p=>p.id!==id);write("si_posts",posts);renderPosts();renderDashboard();toast("Post deleted.")};
$("photo-files").onchange=async e=>{let fs=[...e.target.files];for(let f of fs){if(!f.type.startsWith("image/"))continue;if(f.size>1200000){toast(`${f.name} is over 1.2 MB and was skipped.`);continue}let data=await new Promise(resolve=>{let r=new FileReader();r.onload=()=>resolve(r.result);r.readAsDataURL(f)});photos.unshift({id:String(Date.now())+Math.random(),name:f.name,data});try{write("si_photos",photos)}catch{photos.shift();toast("Browser storage is full. Remove some photos.");break}}e.target.value="";renderPhotos()};
function renderPhotos(){$("photo-grid").innerHTML=photos.map(p=>`<div class="photo-card"><img src="${p.data}" alt="${esc(p.name)}"><div class="muted">${esc(p.name)}</div><button class="outline" onclick="deletePhoto('${p.id}')">Delete</button></div>`).join("")}
window.deletePhoto=id=>{if(!confirm("Delete this photo?"))return;photos=photos.filter(p=>p.id!==id);write("si_photos",photos);renderPhotos()};
renderDashboard();renderMembers();renderPosts();renderPhotos();

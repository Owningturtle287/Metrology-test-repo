const engine=process.env.BROWSER||"chromium";
const driver=require("playwright")[engine];
const http=require("node:http"),fs=require("node:fs"),path=require("node:path"),assert=require("node:assert/strict");
const root=path.resolve("web");
const mime={".jpeg":"image/jpeg",".pptx":"application/vnd.openxmlformats-officedocument.presentationml.presentation",".xlsx":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",".html":"text/html",".js":"text/javascript",".css":"text/css",".svg":"image/svg+xml",".png":"image/png",".woff2":"font/woff2",".webmanifest":"application/manifest+json"};
const server=http.createServer((req,res)=>{const p=path.resolve(root,"."+decodeURIComponent(new URL(req.url,"http://localhost").pathname));const f=p===root?path.join(root,"index.html"):p;if(!f.startsWith(root+path.sep)||!fs.existsSync(f)||!fs.statSync(f).isFile()){res.writeHead(404).end();return}res.setHeader("Content-Type",mime[path.extname(f)]||"application/octet-stream");fs.createReadStream(f).pipe(res)});
(async()=>{
  await new Promise(r=>server.listen(0,"127.0.0.1",r));
  let browser,page;
  try {
    // Use a fresh on-disk profile. Ephemeral WebKit contexts can reject IndexedDB file blobs.
    browser=await driver.launchPersistentContext("",{
      headless:true,viewport:{width:390,height:844},isMobile:true,hasTouch:true,acceptDownloads:true
    });
    page=browser.pages()[0]||await browser.newPage();
    page.setDefaultTimeout(10000);
    const errors=[];
    page.on("pageerror",e=>{errors.push(e.message);console.error(e)});
    const preview=name=>page.screenshot({path:"test-output/"+engine+"-"+name+".png"});
    const find=(role,name,inElement=page)=>inElement.getByRole(role,{name,exact:true});
    const button=name=>find("button",name);
    const tap=async name=>{
      await button(name).tap();
      if(["Edit","Range","Format","View","Slide","Text"].includes(name)){
        await find("group",name+" tools").waitFor();
      }
    };
    const cell=ref=>find("textbox",ref);
    const dialog=page.getByRole("dialog");
    const action=async name=>find("button",name,dialog).tap();
    const confirmDelete=async name=>{
      await action(name);
      await dialog.waitFor({state:"hidden"});
    };
    const borders=mode=>find("combobox","Apply borders").selectOption(mode);
    const open=async file=>{
      await page.locator("#picker").setInputFiles("test-output/"+file);
      await tap("Open");
    };
    const exportFile=async filename=>{
      const pending=page.waitForEvent("download");
      await tap("Export");
      await (await pending).saveAs("test-output/"+filename);
    };
    async function checkRibbon(){
      assert(await page.locator(".office-ribbon").evaluate(e=>e.scrollWidth<=e.clientWidth+1),"Ribbon overflow");
      assert(await page.locator(".office-tool:visible").evaluateAll(buttons=>
        buttons.every(b=>b.getBoundingClientRect().height>=44&&b.getBoundingClientRect().right<=innerWidth)));
    }

    const home="http://127.0.0.1:"+server.address().port+"/";
    const projectLink=home+"?project=Part18";
    const projectFiles=["Part18_Bubble_Drawing.pptx","Part18_Datasheet.xlsx","Part18_Original.jpeg"];
    for(const name of projectFiles){
      const source=path.join("inspections","Part18",name);
      assert(fs.readFileSync(source).equals(fs.readFileSync(path.join(root,source))),name+" is out of date");
    }
    // Exercise both entry points, each starting with no local project.
    await page.goto(engine==="webkit"?home:projectLink);
    if(engine==="webkit"){
      await page.locator("#count").filter({hasNotText:"Loading"}).waitFor();
      await tap("Projects");
      await tap("Open Part18");
    }
    const checkProject=async()=>{
      await find("heading","Part18").waitFor();
      await button("Open "+projectFiles[0]).waitFor();
      assert.deepEqual((await page.locator("#grid .filename").allTextContents()).sort(),projectFiles);
    };
    await checkProject();
    await preview("Part18");
    await tap("Open "+projectFiles[2]);
    const original=dialog.locator("img");
    await original.waitFor();
    assert.equal(await original.evaluate(async img=>{await img.decode();return img.naturalWidth}),1300);
    await action("Done");
    await dialog.waitFor({state:"hidden"});
    await tap("Open "+projectFiles[0]);
    await page.locator(".office-slide img").waitFor();
    const labels=page.locator(".office-slide .office-shape span");
    assert.deepEqual(await labels.allTextContents(),Array.from({length:59},(_,i)=>String(i+1)));
    await tap("View");
    await find("slider","Document zoom").fill("600");
    assert(await labels.evaluateAll(items=>items.every(span=>{
      const a=span.getBoundingClientRect(),b=span.closest(".office-shape").getBoundingClientRect();
      return a.width>0&&a.width<=b.width&&a.height<=b.height+1;
    })));
    await preview("Part18-zoom");
    await button("Select object 60").press("Enter");
    assert.equal(await cell("Text 1").inputValue(),"59");
    await tap("‹ Library");
    await tap("Open "+projectFiles[1]);
    assert.equal(await cell("C4").inputValue(),"Part18");
    assert.equal(await cell("A10").inputValue(),"1");
    assert.equal(await cell("C10").inputValue(),"");
    await tap("View");
    await tap("Rows down");
    assert.equal(await cell("A68").inputValue(),"59");
    assert.equal(await cell("A69").inputValue(),"Remarks:");
    // Save in this disposable browser profile, then reopen through the project link.
    await cell("C68").fill("test");
    await cell("C68").press("Tab");
    await page.getByText("Unsaved changes",{exact:true}).waitFor();
    await tap("Save");
    await page.getByText("Saved in workspace",{exact:true}).waitFor();
    await tap("‹ Library");
    await page.goto(projectLink);
    await checkProject();
    await tap("‹ All projects");
    await button("Actions for Part18").waitFor();
    assert.equal(await button("Open Part18").count(),1);
    await tap("Open Part18");
    await checkProject();
    await tap("Open "+projectFiles[1]);
    await cell("A10").waitFor();
    await tap("View");
    await tap("Rows down");
    assert.equal(await cell("C68").inputValue(),"test");
    await tap("‹ Library");
    console.log("Part18 project import, all three files, editable bubbles and saved edits passed");
    await page.goto(home);
    await page.locator("#count").filter({hasNotText:"Loading"}).waitFor();
    await tap("Datasheets");
    await find("heading","Datasheets").waitFor();
    await open("fixture.xlsx");
    const b2=cell("B2");
    await b2.waitFor();
    assert.equal(await b2.inputValue(),"Original");
    assert.equal(await b2.evaluate(e=>getComputedStyle(e.parentElement).borderBottomColor),"rgb(218, 23, 23)");
    assert.equal(await b2.evaluate(e=>getComputedStyle(e.parentElement).borderBottomWidth),"2px");
    assert.equal(await b2.evaluate(e=>getComputedStyle(e).textAlign),"right");
    assert.equal(await cell("G3").evaluate(e=>e.parentElement.colSpan),2);
    for(const width of [320,390]){
      await page.setViewportSize({width,height:width===320?568:844});
      for(const group of ["Edit","Range","Format","View"]){
        await tap(group);
        await checkRibbon();
        if(width===390)await preview(group);
      }
    }
    const zoom=find("slider","Document zoom");
    assert.equal(await zoom.inputValue(),"100");
    const surface=page.locator(".office-sheet-scroll");
    const geometry=locator=>locator.evaluate(e=>{
      const box=e.getBoundingClientRect();
      return {width:box.width,height:box.height};
    });
    const assertScale=(base,after,factor)=>{
      for(const key of ["width","height"]){
        const expected=base[key]*factor;
        assert(Math.abs(after[key]-expected)<0.75,key+" expected "+expected+", saw "+after[key]);
      }
    };
    const gridParts=[
      page.locator(".office-sheet"),page.locator('[data-cell-ref="B2"]'),b2,
      page.locator('[data-cell-ref="G3"]'),button("Select row 3"),button("Select column B")
    ];
    const baseline=await Promise.all(gridParts.map(geometry));
    for(const percent of [50,85,150,200,100]){
      await zoom.fill(String(percent));
      for(const [i,part] of gridParts.entries()){
        assertScale(baseline[i],await geometry(part),percent/100);
      }
      assert.deepEqual(await surface.evaluate(e=>[e.scrollLeft,e.scrollTop]),[0,0]);
    }
    // Pan into the document and check both the focal point and sticky headers.
    await surface.evaluate(e=>e.scrollTo(260,380));
    const center=()=>surface.evaluate(e=>[e.scrollLeft+e.clientWidth/2,e.scrollTop+e.clientHeight/2]);
    const initial=await center();
    for(const percent of [75,160,100]){
      await zoom.fill(String(percent));
      const current=await center();
      assert(current.every((n,i)=>Math.abs(n-initial[i])<=2),"Zoom lost the viewport center");
      const pinned=await surface.evaluate(e=>{
        const bounds=e.getBoundingClientRect();
        const corner=e.querySelector("thead th").getBoundingClientRect();
        return [corner.left-bounds.left,corner.top-bounds.top];
      });
      assert(pinned.every(n=>Math.abs(n)<=2),"Sheet headers moved off screen");
    }
    await surface.evaluate(e=>e.scrollTo(0,0));
    await tap("Zoom in");
    assert.equal(await zoom.inputValue(),"110");
    await tap("Zoom out");
    assert.equal(await zoom.inputValue(),"100");

    await tap("Format");
    await cell("C3").focus();
    await borders("all");
    await tap("Center");
    await tap("Edit");
    await tap("Symbols");
    await action("Position");
    assert.equal(await cell("C3").inputValue(),"⌖");
    const range=cell("Formatting range");
    await tap("Range");
    await range.fill("A4:B5");
    await tap("Apply range");
    await tap("Format");
    await borders("outside");

    // A header should expose the right tools from any tab.
    const row2=button("Select row 2");
    await row2.tap();
    assert.equal(await row2.getAttribute("aria-pressed"),"true");
    await checkRibbon();
    await preview("Header");
    await tap("Size & more");
    await action("Insert above");
    await dialog.waitFor({state:"hidden"});
    await page.locator('.office-editor:not([inert])').waitFor();
    assert.equal(await cell("B3").inputValue(),"Original");
    assert.equal(await cell("E4").inputValue(),"=B3");
    await row2.tap();
    await tap("Size & more");
    await action("Delete rows");
    await confirmDelete("Delete row");
    assert.equal(await b2.inputValue(),"Original");

    await tap("Select column C");
    await tap("Insert left");
    await page.locator('.office-editor:not([inert])').waitFor();
    assert.equal(await cell("D3").inputValue(),"⌖");
    await tap("Select column C");
    await tap("Size & more");
    await action("Delete columns");
    await confirmDelete("Delete column");
    assert.equal(await cell("C3").inputValue(),"⌖");

    await tap("Select column B");
    await tap("Size & more");
    await find("spinbutton","Column width").fill("155");
    await action("Apply size");
    assert(await b2.evaluate(e=>e.parentElement.getBoundingClientRect().width)>135);
    await row2.tap();
    await tap("Size & more");
    await find("spinbutton","Row height").fill("36");
    await action("Apply size");
    assert(await b2.evaluate(e=>e.parentElement.getBoundingClientRect().height)>30);
    assert(await b2.evaluate(e=>parseFloat(getComputedStyle(e).fontSize))>=16,"iOS focus font");
    const a7=cell("A7");
    await a7.fill("Merged heading");
    await tap("Range");
    await range.fill("A7:C7");
    await tap("Apply range");
    await tap("Merge & Center");
    assert.equal(await a7.inputValue(),"Merged heading");
    assert.equal(await a7.evaluate(e=>e.parentElement.colSpan),3);
    assert.equal(await a7.evaluate(e=>getComputedStyle(e).textAlign),"center");
    await tap("Unmerge");
    assert.equal(await a7.evaluate(e=>e.parentElement.colSpan),1);
    await cell("B7").waitFor();
    await a7.focus();
    await tap("Pick range");
    await cell("C7").tap();
    await tap("Merge & Center");
    assert.equal(await a7.evaluate(e=>e.parentElement.colSpan),3);

    await tap("Select");
    assert.equal(await button("Done").getAttribute("aria-pressed"),"true");
    const pick=ref=>find("gridcell","Select cell "+ref).tap();
    await pick("A8");await pick("C8");await pick("B9");
    assert.equal(await page.locator(".multi-picked").count(),3);
    await pick("C8");
    assert.equal(await page.locator(".multi-picked").count(),2);
    await tap("Format");
    await borders("all");
    assert.equal(await page.locator(".multi-picked").count(),2);
    await tap("Right");
    assert.equal(await page.locator(".multi-picked").count(),2);
    await tap("Done");
    assert.equal(await button("Select").getAttribute("aria-pressed"),"false");
    assert.equal(await page.locator(".multi-picked").count(),2);
    await tap("Clear selection");
    assert.equal(await page.locator(".multi-picked").count(),0);
    await tap("Select");await pick("A10");await pick("B10");await pick("C10");
    await tap("Range");
    await tap("Merge & Center");
    assert.equal(await page.locator('[data-cell-ref="A10"]').evaluate(e=>e.colSpan),3);
    await tap("Done");
    await tap("Clear selection");

    await cell("A12").fill("Keep row 12");
    await cell("A14").fill("Keep row 14");
    await tap("Select row 11");await tap("Select");await tap("Select row 13");
    assert.equal(await page.locator('[data-office-axis="r"].office-header-selected').count(),2);
    assert(await button("Insert above").isDisabled());
    await tap("Delete rows");
    assert.match(await dialog.innerText(),/11, 13/);
    assert.match(await dialog.innerText(),/shift up/);
    await preview("Delete");
    await action("Cancel");
    assert.equal(await cell("A12").inputValue(),"Keep row 12");
    await tap("Delete rows");await confirmDelete("Delete rows");
    assert.equal(await cell("A11").inputValue(),"Keep row 12");
    assert.equal(await cell("A12").inputValue(),"Keep row 14");
    await tap("Undo deletion");
    assert.equal(await cell("A11").inputValue(),"");
    assert.equal(await cell("A12").inputValue(),"Keep row 12");
    await tap("Select");await tap("Select row 11");await tap("Select row 13");
    await tap("Done");await tap("More");await action("Delete rows");await confirmDelete("Delete rows");
    assert.equal(await cell("A11").inputValue(),"Keep row 12");

    await cell("L1").scrollIntoViewIfNeeded();
    await cell("J1").fill("Keep J");await cell("L1").fill("Keep L");
    await tap("Select");
    await button("Done").waitFor();
    await tap("Select column I");await tap("Select column K");
    assert.equal(await page.locator('[data-office-axis="c"].office-header-selected').count(),2);
    await tap("Delete columns");
    assert.match(await dialog.innerText(),/shift left/);
    await confirmDelete("Delete columns");
    assert.equal(await cell("I1").inputValue(),"Keep J");
    assert.equal(await cell("J1").inputValue(),"Keep L");
    assert.equal(await page.locator(".range-selected").count(),0);
    await cell("A13").scrollIntoViewIfNeeded();
    await cell("A13").fill("Discard");
    await tap("Clear contents");
    assert.equal(await cell("A13").inputValue(),"");
    assert.equal(await cell("A12").inputValue(),"Keep row 14");
    await tap("Save");
    await page.getByText("Saved in workspace",{exact:true}).waitFor();
    await exportFile("edited.xlsx");

    await tap("‹ Library");
    await page.locator(".office-editor").waitFor({state:"detached"});
    await page.reload();
    await tap("Datasheets");
    await tap("Open");
    await b2.waitFor();
    assert.equal(await cell("A12").inputValue(),"Keep row 14");
    assert.equal(await cell("J1").inputValue(),"Keep L");
    // Repeating the deletion through a range keeps other rows intact.
    await row2.tap();
    await tap("Size & more");
    await find("spinbutton","Number of rows").fill("2");
    await action("Select range");
    await tap("Delete rows");
    await confirmDelete("Delete rows");
    assert.equal(await cell("E3").inputValue(),"=SUM($A$9:A10)");
    await tap("Undo deletion");
    assert.equal(await b2.inputValue(),"Original");
    // The filter header cannot be removed while its filter is active.
    await tap("Select row 1");await tap("Delete row");await action("Delete row");
    await dialog.getByRole("alert").filter({hasText:"filter headings"}).waitFor();
    await action("Cancel");
    assert.equal(await b2.inputValue(),"Original");
    await tap("‹ Library");
    // The bundled source must match the attachment byte for byte.
    const template=fs.readFileSync(path.join(root,"templates","Metrology Datasheet-template.xlsx"));
    assert.equal(require("node:crypto").createHash("sha256").update(template).digest("hex"),
      "ec6f55958546c9e964d299580e65b19eb671aad1d7fa818fea2a9a2b5cd09f60");
    await button("Use template").waitFor();
    await preview("Datasheets");
    await tap("Use template");
    await action("Cancel");
    await tap("Use template");
    await cell("File name").fill("Inspection 1");
    await action("Create copy");
    await cell("A9").waitFor();
    assert.equal(await cell("A9").inputValue(),"Dim #");
    await preview("Template");
    await tap("View");
    for(const percent of [50,65,100,200]){
      await zoom.fill(String(percent));
      const labels=await surface.evaluate(e=>{
        const all=Array.from(e.querySelectorAll("td input")).filter(input=>input.value);
        const clipped=all.filter(input=>input.scrollWidth>input.clientWidth+1);
        return {count:all.length,clipped:clipped.map(input=>input.value)};
      });
      assert.equal(labels.count,15);
      assert.deepEqual(labels.clipped,[],"Clipped labels at "+percent+"%: "+labels.clipped.join(", "));
      if(percent===65)await preview("Zoom-out");
      if(percent===200)await preview("Zoom-in");
    }
    await tap("200%");
    assert.equal(await zoom.inputValue(),"100");
    await tap("Edit");
    await exportFile("fresh.xlsx");
    await cell("C11").fill("34");
    await tap("Select row 10");
    await tap("Delete row");
    await confirmDelete("Delete row");
    assert.equal(await cell("C10").inputValue(),"34");
    await tap("Select column B");
    await tap("Delete column");
    await confirmDelete("Delete column");
    assert.equal(await cell("B10").inputValue(),"34");
    await tap("Save");
    await page.getByText("Saved in workspace",{exact:true}).waitFor();
    await tap("‹ Library");
    await button("Open Inspection 1.xlsx").waitFor();
    if(engine==="chromium"){
      await page.waitForFunction(()=>!!navigator.serviceWorker.controller);
      await browser.setOffline(true);
    }
    await tap("Use template");
    await cell("File name").fill("Inspection 1.xlsx");
    await action("Create copy");
    await dialog.getByRole("alert").filter({hasText:"already exists"}).waitFor();
    await cell("File name").fill("Inspection 2");
    await action("Create copy");
    await cell("C10").waitFor();
    assert.equal(await cell("C10").inputValue(),"");
    await exportFile("second.xlsx");
    await tap("‹ Library");
    if(engine==="chromium")await browser.setOffline(false);
    await tap("Open Inspection 1.xlsx");
    await cell("B10").waitFor();
    assert.equal(await cell("B10").inputValue(),"34");
    await tap("‹ Library");
    await tap("Bubble Drawings");
    await find("heading","Bubble Drawings").waitFor();
    await open("slides.pptx");
    await button("Text box").waitFor();
    await checkRibbon();
    assert(await button("Delete object").isDisabled());
    await tap("Text box");
    assert(await button("Delete object").isEnabled());
    await cell("Text 1").fill("Diameter");
    await tap("Text");await tap("Center");await tap("Symbols");await action("Diameter");
    assert.equal(await cell("Text 1").inputValue(),"Diameter⌀");
    await tap("Slide");await tap("Next");await tap("Previous");
    assert(await button("Delete object").isDisabled());
    await tap("Select object 1");
    assert.equal(await cell("Text 1").inputValue(),"Diameter⌀");
    await preview("Slide");
    await tap("View");
    const slideParts=[".office-slide",".office-shape",".office-shape span"].map(s=>page.locator(s));
    const canvas=await slideParts[0].elementHandle();
    const slideBase=await Promise.all(slideParts.map(geometry));
    for(const percent of [50,175,100]){
      await zoom.fill(String(percent));
      assert(await canvas.evaluate(e=>e.isConnected),"Zoom replaced the slide canvas");
      for(const [i,part] of slideParts.entries()){
        assertScale(slideBase[i],await geometry(part),percent/100);
      }
    }
    await exportFile("edited.pptx");
    assert.deepEqual(errors,[]);
    console.log("Mobile browser editor tests passed");
  } catch(e) {
    if(page){
      await page.screenshot({path:"test-output/"+engine+"-failure.png"});
      console.error("Workspace message",await page.locator("#toast").textContent());
      console.error("Editor state", (await page.locator("body").innerText()).slice(0,1000));
    }
    throw e;
  } finally {
    if(browser)await browser.close();
    server.close();
  }
})().catch(e=>{console.error(e);process.exitCode=1});

/* Effective Inbox dates leave RFC Date intact. Separate native sort handlers
 * preserve individual-message ordering when native threading is disabled. */
function snoozeInboxDate(headers) {
  let latest=0;
  for(const header of headers)latest=Math.max(latest,header.dateInSeconds||header.date/1000000||0,Number(header.getStringProperty?.('thunderGSnoozeReturned'))||0);
  return latest;
}

function createSnoozeOrder() {
  const {ThreadPaneColumns}=ChromeUtils.importESModule('chrome://messenger/content/ThreadPaneColumns.mjs');
  const messageColumn='gmSnoozeOrder',threadColumn='gmSnoozeThreadOrder';
  const columns=[messageColumn,threadColumn],panes=new Set(),callbacks=new Map();
  function owns(id){const column=ThreadPaneColumns.getCustomColumns().find(column=>column.id===id);return !!column&&(!column.handler||column.handler.getSortLongForRow===callbacks.get(id));}
  const value=header=>snoozeInboxDate([header]);
  function threadValue(header){
    let date=value(header);
    try{const thread=header.folder.msgDatabase.getThreadContainingMsgHdr(header);for(let i=0;i<thread.numChildren;i++)date=Math.max(date,value(thread.getChildHdrAt(i)));}catch(_){}
    return Math.floor(date);
  }
  for(const id of columns){
    if(ThreadPaneColumns.getCustomColumns().some(column=>column.id===id))ThreadPaneColumns.removeCustomColumn(id);
    const sortCallback=id===threadColumn?threadValue:header=>Math.floor(value(header));
    callbacks.set(id,sortCallback);
    ThreadPaneColumns.addCustomColumn(id,{
    name:gmText(id===threadColumn?'Inbox thread order':'Inbox order'),hidden:true,sortable:true,
    textCallback:header=>new Date(value(header)*1000).toLocaleString(),
    sortCallback,
    });
  }
  function attach(win){
    let busy=false,lastView=null,lastSignature='',lastRevision=-1,lastFolder=null,mailRevision=0,lastMailRevision=0;
    const folderCache=new Map();
    const signature=view=>[win.gFolder?.URI,view.rowCount,view.viewFlags,view.sortType,view.sortOrder,view.curCustomColumn,thunderGSnooze.orderRevision||0,mailRevision].join('|');
    function refresh(force=false){
      if(busy||!win.gDBView||!win.gViewWrapper)return;
      // Native drag/drop and Betterbird keyboard rethreading retain row indices.
      // Do not invalidate those rows until the native operation has finished.
      const tree=win.document?.getElementById?.('threadTree');
      if(tree?.hasAttribute?.('data-gm-dragging')||tree?.inKeyDnD||tree?.querySelector?.('tr.drag-source'))return;
      const view=win.gDBView,folder=win.gFolder;
      const currentSignature=signature(view);
      if(!force&&view===lastView&&currentSignature===lastSignature)return;
      const inbox=!!(folder?.flags&Ci.nsMsgFolderFlags.Inbox);
      if(win.gViewWrapper.showGroupedBySort)return;
      const custom=columns.includes(view.curCustomColumn);
      if(!custom&&(!inbox||view.sortType!==Ci.nsMsgViewSortType.byDate))return;
      const threaded=!!(view.viewFlags&Ci.nsMsgViewFlagsType.kThreadedDisplay);
      const revision=thunderGSnooze.orderRevision||0;
      if(!custom){
        const cached=folder?.URI&&folder.URI!==lastFolder?folderCache.get(folder.URI):null;
        if(cached&&cached.returned===false&&cached.rowCount===view.rowCount&&cached.viewFlags===view.viewFlags&&
           cached.sortType===view.sortType&&cached.sortOrder===view.sortOrder&&cached.revision===revision&&cached.mailRevision===mailRevision){
          lastView=view;lastSignature=currentSignature;lastRevision=revision;lastFolder=folder.URI;
          return;
        }
        let returned=false;
        const seenThreads=new Set();
        for(let i=0;i<view.rowCount&&!returned;i++){
          const header=view.getMsgHdrAt(i);if(!header)continue;
          returned=!!header.getStringProperty('thunderGSnoozeReturned');
          if(!returned&&threaded&&!(view.getLevel?.(i)>0)&&view.isContainer?.(i)!==false){
            const thread=view.getThreadContainingMsgHdr(header);
            if(!thread)continue;
            if(thread.threadKey!==undefined){
              if(seenThreads.has(thread.threadKey))continue;
              seenThreads.add(thread.threadKey);
            }
            for(let child=0;child<thread.numChildren&&!returned;child++)returned=!!thread.getChildHdrAt(child).getStringProperty('thunderGSnoozeReturned');
          }
        }
        if(!returned){
          // Cache negative scans per folder URI so switching back to Unified
          // Inbox (which constructs a new gDBView) avoids re-walking every row.
          if(folder?.URI)folderCache.set(folder.URI,{returned:false,rowCount:view.rowCount,viewFlags:view.viewFlags,sortType:view.sortType,sortOrder:view.sortOrder,revision,mailRevision});
          lastView=view;lastSignature=currentSignature;
          lastRevision=revision;lastFolder=folder?.URI;
          return;
        }
        if(folder?.URI)folderCache.delete(folder.URI);
      }
      busy=true;
      try{
        const column=inbox?(threaded?threadColumn:messageColumn):'dateCol',order=view.sortOrder;
        // Expanding a thread changes rowCount, but not its ordering keys. Keep
        // the native expansion and selection intact for Betterbird rethreading.
        if(custom&&column===view.curCustomColumn&&view===lastView&&folder?.URI===lastFolder&&revision===lastRevision&&mailRevision===lastMailRevision){lastSignature=currentSignature;return;}
        // Native views cache custom sort keys. Invalidate them when a reminder
        // returns or the asynchronous unified view changes, even at equal size.
        if(custom&&inbox)win.gViewWrapper.sort('dateCol',order);
        win.gViewWrapper.sort(column,order);
        lastView=win.gDBView;lastSignature=signature(lastView);lastRevision=revision;lastMailRevision=mailRevision;lastFolder=folder?.URI;
      }finally{busy=false;}
    }
    const changed=()=>refresh(true);
    const snoozeChanged=()=>{folderCache.clear();refresh(true);};
    // New children of collapsed threads do not change the visible row count.
    // Invalidate custom keys after native processing, using the existing poll.
    const notifications=typeof MailServices!=='undefined'?MailServices.mfn:null;
    const listener={msgAdded(header){
      if(header?.folder?.URI===win.gFolder?.URI || win.gFolder?.isSpecialFolder?.(Ci.nsMsgFolderFlags.Virtual,false)){mailRevision++;folderCache.clear();}
    }};
    const addedFlag=Ci.nsIMsgFolderNotificationService?.msgAdded;
    if(notifications && addedFlag)notifications.addListener(listener,addedFlag);
    win.addEventListener('folderURIChanged',changed);
    const unsubscribe=thunderGSnooze.subscribe(snoozeChanged);
    // Some native views complete their asynchronous load after folderURIChanged.
    const timer=win.setInterval(()=>refresh(false),2000);panes.add(win);refresh();
    return {close(){if(notifications && addedFlag)notifications.removeListener(listener);unsubscribe();win.clearInterval(timer);win.removeEventListener('folderURIChanged',changed);folderCache.clear();panes.delete(win);if(owns(win.gDBView?.curCustomColumn))win.gViewWrapper.sort('dateCol',win.gDBView.sortOrder);}};
  }
  return {attach,close(){for(const win of panes){try{if(owns(win.gDBView?.curCustomColumn))win.gViewWrapper.sort('dateCol',win.gDBView.sortOrder);}catch(_){/* A closed mail tab has no live view to restore. */}}panes.clear();for(const id of columns)if(owns(id))ThreadPaneColumns.removeCustomColumn(id);}};
}

function updateRoster() {return withTestWorkspaceLock_(()=>updateRosterTestImpl_());}
function updateRosterTestImpl_() {
  const ctx=requireTestFactionContext_();
  const rows=fetchTestFactionRoster_(ctx.key,ctx.props);
  if(requireTestFactionContext_().key!==ctx.key)throw Error("TEST faction changed during roster retrieval.");
  writeTestRoster_(ctx.ss,rows);
  ctx.ss.toast("Successfully updated "+ctx.spec.name+" roster with "+rows.length+" members.","TEST faction",5);
}

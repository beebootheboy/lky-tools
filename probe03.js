function photo(n,source){
 if(n===4)return "Function ready";
 const address=n===1?'https://beebootheboy.github.io/lky-tools/Filter80.png':n===2?'https://beebootheboy.github.io/lky-tools/Files80.png':n===3&&typeof source==='string'&&/^https:[/][/][a-z0-9-]+[.]sharepoint[.]com[/][^?#]+[/]WebProbe01[.]png$/i.test(source)?source:null;
 if(!address)return "Unknown test ID";
 return {type:"WebImage",address:address,altText:"Synthetic icon"};
}
CustomFunctions.associate("PHOTO",photo);

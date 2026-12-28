/* Custom functions. Namespace PZ. No network calls. */
function bearing(x1,y1,x2,y2){var d=Math.atan2(x2-x1,-(y2-y1))*180/Math.PI;return (d+360)%360;}
function shareLink(x,y,z,zoom){return "#"+Math.round(x)+"x"+Math.round(y)+"x"+(zoom||4)+(z?"/z:"+z:"");}
function parseCoord(text){var m=String(text).match(/(\d+)x(\d+)x(\d+)/);return m?m[1]+","+m[2]+",zoom "+m[3]:"No coordinates found";}
function calPerKg(calories,weightKg){return weightKg>0?calories/weightKg:0;}
function etaMinutes(tiles,mode){var s={walk:120,run:200,drive:800};return tiles/(s[mode]||120);}
CustomFunctions.associate("BEARING",bearing);
CustomFunctions.associate("SHARELINK",shareLink);
CustomFunctions.associate("PARSECOORD",parseCoord);
CustomFunctions.associate("CALPERKG",calPerKg);
CustomFunctions.associate("ETA",etaMinutes);

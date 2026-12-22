
const GEOAPIFY_API_KEY = "4127fb8b9c3e418b8693ea38fdb4578b";
const MAX_DELAY_MINUTES = 60;
const MAX_DELAY_MS = MAX_DELAY_MINUTES * 60 * 1000;
const ideInput = document.getElementById('ideInput');
const dataFirstInput = document.getElementById('dataFirstInput');
const poiInput = document.getElementById('poiInput');
const processBtn = document.getElementById('processBtn');
let POIS = [];
function isPointInPolygon(lat, lon, polygon) {
  let inside = false;
  for (let i=0,j=polygon.length-1;i<polygon.length;j=i++) {
    const xi=polygon[i][0],yi=polygon[i][1],xj=polygon[j][0],yj=polygon[j][1];
    if ((yi>lat)!==(yj>lat) && lon<((xj-xi)*(lat-yi))/((yj-yi)||0.0000001)+xi) inside=!inside;
  }
  return inside;
}
function parseDate(raw) {
  if(raw instanceof Date) return Number.isNaN(raw.getTime())?null:raw;
  if(typeof raw!=='string'||!raw.trim()) return null;
  const d=new Date(raw.trim().replace(' ','T'));
  return Number.isNaN(d.getTime())?null:d;
}
async function reverseGeocode(lat,lon) {
  try {
    const response=await fetch(`https://api.geoapify.com/v1/geocode/reverse?lat=${lat}&lon=${lon}&lang=fr&apiKey=${GEOAPIFY_API_KEY}`);
    if(!response.ok) throw new Error(`Geoapify HTTP ${response.status}`);
    const json=await response.json();
    const p=json?.features?.[0]?.properties;
    return p?.city||p?.county||p?.state||p?.formatted||null;
  } catch(e) {console.error('Reverse geocoding error:',e);return null;}
}
async function processVehicle(f) {
  const longitude=Number(f.position?.LON??f.longitude);
  const latitude=Number(f.position?.LAT??f.latitude);
  const matricule=f.gps_alias??f.matricule??f.thing_matricule??'N/A';
  const agence=f.car_group??f.groupe_vehicule?.[0]?.thing_group_designation??f.groupes?.map(g=>g.groupe_designation).join(', ')??'N/A';
  const dateRaw=f.position?.date??f.date_dernier_signal;
  const result={Matricule:matricule,Agence:agence,Longitude:longitude,Latitude:latitude,Dernier_Date:dateRaw??null,Location:null,GPS_Status:'GPS actif'};
  if(!Number.isFinite(latitude)||!Number.isFinite(longitude)||latitude < -90||latitude > 90||longitude < -180||longitude > 180){result.GPS_Status='Coordonnees GPS invalides';return result;}
  const parsedDate=parseDate(dateRaw);
  if(!parsedDate){result.GPS_Status='Date GPS invalide';return result;}
  if(Date.now()-parsedDate.getTime()>MAX_DELAY_MS){result.GPS_Status=`GPS non actualise depuis ${dateRaw}`;return result;}
  const poi=POIS.find(p=>Array.isArray(p.points)&&p.points.length>=3&&isPointInPolygon(latitude,longitude,p.points));
  if(poi){result.GPS_Status='GPS actif (dans POI)';result.Location=[poi.name,poi.commune,poi.wilaya].filter(Boolean).join(', ');}
  else {result.GPS_Status='GPS actif (hors POI)';result.Location=await reverseGeocode(latitude,longitude);}
  return result;
}
function sendPositionsToPilotage(rows) {
  if(!window.opener||window.opener.closed){console.info('Pilotage non ouvert comme fenetre parente; export Excel conserve.');return;}
  const positions=rows.filter(r=>r.Matricule&&r.Matricule!=='N/A'&&Number.isFinite(r.Latitude)&&Number.isFinite(r.Longitude)&&parseDate(r.Dernier_Date))
    .map(r=>({matricule:r.Matricule,agence:r.Agence,latitude:r.Latitude,longitude:r.Longitude,gps_date:parseDate(r.Dernier_Date).toISOString()}));
  if(!positions.length){console.warn('Aucune position valide a transmettre');return;}
  window.opener.postMessage({type:'SYN2026_GPS_EXCEL_POSITIONS',positions},'*');
  console.info(`${positions.length} positions transmises a Pilotage (en attente confirmation Supabase)`);
}
window.addEventListener('message',event=>{
  if(event.source!==window.opener||event.data?.type!=='PILOTAGE_GPS_ACK')return;
  if(event.data.ok)console.info('Pilotage a enregistre les positions:',event.data.count);
  else console.error('Synchronisation Pilotage echouee:',event.data.error);
});
processBtn.addEventListener('click',async()=>{
  try {
    const ideFile=ideInput.files?.[0],dataFirstFile=dataFirstInput.files?.[0],poiFile=poiInput.files?.[0];
    if(!ideFile||!dataFirstFile||!poiFile){alert('Veuillez selectionner les trois fichiers requis.');return;}
    const ideData=JSON.parse(await ideFile.text());
    const dataFirstData=JSON.parse(await dataFirstFile.text());
    POIS=JSON.parse(await poiFile.text());
    const fleet=[...(ideData?.fleet||[]),...(dataFirstData?.data||[])];
    if(!fleet.length){alert('Aucun vehicule trouve.');return;}
    processBtn.disabled=true;processBtn.textContent='Traitement...';
    const fleetGPS=[];
    for(const f of fleet){try{fleetGPS.push(await processVehicle(f));}catch(e){console.error('Vehicule non traite:',e);}}
    const worksheet=XLSX.utils.json_to_sheet(fleetGPS);
    const workbook=XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook,worksheet,'FleetGPS');
    XLSX.writeFile(workbook,'fleetGPS.xlsx');
    sendPositionsToPilotage(fleetGPS);
    alert('Excel exporte. Transmission a Pilotage lancee si le portail a ete ouvert depuis son bouton Carte GPS.');
  }catch(e){console.error(e);alert('Erreur pendant le traitement GPS.');}
  finally{processBtn.disabled=false;processBtn.textContent='Process';}
});
ssBtn");

/* GLOBAL POI STORAGE */
let POIS = [];

/* =========================================
   POINT IN POLYGON
========================================= */
function isPointInPolygon(lat, lon, polygon) {
  let inside = false;

  for (let i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
    const xi = polygon[i][0];
    const yi = polygon[i][1];

    const xj = polygon[j][0];
    const yj = polygon[j][1];

    const intersect =
      yi > lat !== yj > lat &&
      lon < ((xj - xi) * (lat - yi)) / ((yj - yi) || 0.0000001) + xi;

    if (intersect) {
      inside = !inside;
    }
  }

  return inside;
}

/* =========================================
   SAFE DATE PARSER
========================================= */
function parseDate(dateRaw) {
  if (typeof dateRaw !== "string") {
    return null;
  }

  const clean = dateRaw.trim();

  if (!clean) {
    return null;
  }

  const date = new Date(clean.replace(" ", "T"));

  if (isNaN(date.getTime())) {
    return null;
  }

  return date;
}

/* =========================================
   REVERSE GEOCODING
========================================= */
async function reverseGeocode(lat, lon) {
  try {
    const response = await fetch(
      `https://api.geoapify.com/v1/geocode/reverse?lat=${lat}&lon=${lon}&lang=fr&apiKey=${GEOAPIFY_API_KEY}`
    );

    const json = await response.json();

    const props = json?.features?.[0]?.properties;

    return (
      props?.city ||
      props?.county ||
      props?.state ||
      props?.formatted ||
      null
    );
  } catch (error) {
    console.error("Reverse geocoding error:", error);
    return null;
  }
}

/* =========================================
   PROCESS VEHICLE
========================================= */
async function processVehicle(f) {
  const longitude = Number(f.position?.LON ?? f.longitude);
  const latitude = Number(f.position?.LAT ?? f.latitude);

  const matricule =
    f.gps_alias ??
    f.matricule ??
    f.thing_matricule ??
    "N/A";

  const agence =
    f.car_group ??
    f.groupe_vehicule?.[0]?.thing_group_designation ??
    f.groupes?.map(g => g.groupe_designation).join(", ") ??
    "N/A";

  const dateRaw = f.position?.date ?? f.date_dernier_signal;

  if (!Number.isFinite(latitude) || !Number.isFinite(longitude)) {
    return {
      Matricule: matricule,
      Agence: agence,
      Longitude: longitude,
      Latitude: latitude,
      Dernier_Date: dateRaw ?? null,
      Location: null,
      GPS_Status: "Coordonnées GPS invalides",
    };
  }

  const parsedDate = parseDate(dateRaw);

  let gpsStatus = "GPS actif";
  let location = null;

  if (parsedDate) {
    const diffMs = Date.now() - parsedDate.getTime();

    if (diffMs > MAX_DELAY_MS) {
      return {
        Matricule: matricule,
        Agence: agence,
        Longitude: longitude,
        Latitude: latitude,
        Dernier_Date: dateRaw,
        Location: null,
        GPS_Status: `GPS non actualisé depuis ${dateRaw}`,
      };
    }
  }

  const matchedPOI = POIS.find((poi) =>
  Array.isArray(poi.points) &&
  isPointInPolygon(latitude, longitude, poi.points)
);


  if (matchedPOI) {
    gpsStatus = "GPS actif (dans POI)";

    location = [
      matchedPOI.name,
      matchedPOI.commune,
      matchedPOI.wilaya,
    ]
      .filter(Boolean)
      .join(", ");
  } else {
    gpsStatus = "GPS actif (hors POI)";

    const city = await reverseGeocode(latitude, longitude);

    location = city;
  }

  return {
    Matricule: matricule,
    Agence: agence,
    Longitude: longitude,
    Latitude: latitude,
    Dernier_Date: dateRaw ?? null,
    Location: location,
    GPS_Status: gpsStatus,
  };
}

/* =========================================
   MAIN PROCESS
========================================= */
processBtn.addEventListener("click", async () => {
  try {
    const ideFile = ideInput.files?.[0];
    const dataFirstFile = dataFirstInput.files?.[0];
    const poiFile = poiInput.files?.[0];

    if (!ideFile || !dataFirstFile || !poiFile) {
      alert("Please select all required files.");
      return;
    }

    const ideData = JSON.parse(await ideFile.text());
    const dataFirstData = JSON.parse(await dataFirstFile.text());

    POIS = JSON.parse(await poiFile.text());

    const fleet = [
      ...(ideData?.fleet || []),
      ...(dataFirstData?.data || []),
    ];

    if (!fleet.length) {
      alert("No fleet data found.");
      return;
    }

    processBtn.disabled = true;
    processBtn.textContent = "Processing...";

   const fleetGPS = [];

for (const f of fleet) {
  try {
    const result = await processVehicle(f);
    fleetGPS.push(result);
  } catch (err) {
    console.error("Error processing vehicle:", err);
  }
}
``

    const worksheet = XLSX.utils.json_to_sheet(fleetGPS);
    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      "FleetGPS"
    );

    XLSX.writeFile(workbook, "fleetGPS.xlsx");
    console.log("FINAL RESULT:", fleetGPS);

    alert("Excel exported successfully.");
  } catch (error) {
    console.error(error);
    alert("An error occurred while processing files.");
  } finally {
    processBtn.disabled = false;
    processBtn.textContent = "Process";
  }
});

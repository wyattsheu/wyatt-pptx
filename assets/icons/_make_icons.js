const fs=require('fs'),path=require('path'),React=require('react'),{renderToStaticMarkup}=require('react-dom/server'),sharp=require('sharp'),fa=require('react-icons/fa');
const out=process.argv[2];
const map={check:'FaCheck',x:'FaTimes',warning:'FaExclamationTriangle',camera:'FaCamera',puzzle:'FaPuzzlePiece',robot:'FaRobot',cube:'FaCube',
'chart-line':'FaChartLine','chart-bar':'FaChartBar',flask:'FaFlask',idea:'FaLightbulb',target:'FaBullseye',clock:'FaClock',gears:'FaCogs',
database:'FaDatabase',eye:'FaEye',hand:'FaHandPaper',layers:'FaLayerGroup',pin:'FaMapMarkerAlt',question:'FaQuestion',search:'FaSearch',
sync:'FaSyncAlt',rocket:'FaRocket',user:'FaUser',users:'FaUsers',book:'FaBook',code:'FaCode',chip:'FaMicrochip',graph:'FaProjectDiagram',
filter:'FaFilter',route:'FaRoute',undo:'FaUndoAlt',bolt:'FaBolt',shield:'FaShieldAlt',file:'FaFileAlt',video:'FaVideo',arrow:'FaArrowRight',
flag:'FaFlagCheckered',hourglass:'FaHourglassHalf',tools:'FaTools',brain:'FaBrain',map:'FaMap',lock:'FaLock',star:'FaStar',
image:'FaImage',globe:'FaGlobe',server:'FaServer',calendar:'FaCalendarAlt',
// v3.4: research, robotics, systems, data and status glyphs
microscope:'FaMicroscope',atom:'FaAtom',dna:'FaDna',vial:'FaVial',wrench:'FaWrench',gear:'FaCog',compass:'FaCompass',
crosshair:'FaCrosshairs',expand:'FaExpandArrowsAlt',compress:'FaCompressArrowsAlt',download:'FaDownload',upload:'FaUpload',
cloud:'FaCloud',laptop:'FaLaptopCode',terminal:'FaTerminal',bug:'FaBug',branch:'FaCodeBranch',play:'FaPlay',pause:'FaPause',
stop:'FaStop','chart-pie':'FaChartPie','chart-area':'FaChartArea',table:'FaTable',list:'FaListUl',tasks:'FaTasks',
clipboard:'FaClipboardCheck',scale:'FaBalanceScale',swap:'FaExchangeAlt',shuffle:'FaRandom',tree:'FaSitemap',
network:'FaNetworkWired',stream:'FaStream',wave:'FaWaveSquare',signal:'FaSignal',wifi:'FaWifi',satellite:'FaSatelliteDish',
car:'FaCar',plane:'FaPlane',walk:'FaWalking',pointer:'FaHandPointer',grip:'FaHandRock',handshake:'FaHandshake',
'eye-off':'FaEyeSlash',ruler:'FaRulerCombined',polygon:'FaDrawPolygon',cubes:'FaCubes',box:'FaBoxOpen',truck:'FaTruck',
factory:'FaIndustry',graduate:'FaGraduationCap',award:'FaAward',trophy:'FaTrophy','thumbs-up':'FaThumbsUp',
'thumbs-down':'FaThumbsDown',comment:'FaComments',mail:'FaEnvelope',bell:'FaBell',key:'FaKey',info:'FaInfo',plus:'FaPlus',
minus:'FaMinus',equals:'FaEquals',percent:'FaPercent','arrow-up':'FaArrowUp','arrow-down':'FaArrowDown',
'arrow-left':'FaArrowLeft',link:'FaLink',unlink:'FaUnlink',send:'FaPaperPlane',magic:'FaMagic',palette:'FaPalette',
pen:'FaPen',trash:'FaTrashAlt',save:'FaSave',folder:'FaFolderOpen',disk:'FaHdd',memory:'FaMemory',battery:'FaBatteryHalf',
thermometer:'FaThermometerHalf',speed:'FaTachometerAlt',stopwatch:'FaStopwatch',history:'FaHistory',redo:'FaRedoAlt',
infinity:'FaInfinity',dice:'FaDice',gamepad:'FaGamepad',vr:'FaVrCardboard',mic:'FaMicrophone',language:'FaLanguage',
coins:'FaCoins',leaf:'FaLeaf',sun:'FaSun',fire:'FaFire',mountain:'FaMountain',home:'FaHome',building:'FaBuilding',
heartbeat:'FaHeartbeat','user-check':'FaUserCheck','user-cog':'FaUserCog',mobile:'FaMobileAlt',desktop:'FaDesktop',
sliders:'FaSlidersH',toggle:'FaToggleOn',grid:'FaTh',group:'FaObjectGroup',crop:'FaCrop',contrast:'FaAdjust'};
(async()=>{for(const [k,v] of Object.entries(map)){const C=fa[v];if(!C){console.log('missing',v);continue}
const svg=renderToStaticMarkup(React.createElement(C,{color:'#FFFFFF',size:256}));
await sharp(Buffer.from(svg)).png().toFile(path.join(out,k+'.png'));}
console.log(Object.keys(map).length,'icons')})();

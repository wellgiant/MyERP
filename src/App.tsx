import React, { useState, useEffect, useRef, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { 
  Package, Search, Upload, AlertTriangle, CheckCircle2, TrendingDown, 
  ShoppingCart, RefreshCw, Server, Database, ArrowRight, ArrowLeft, 
  Wifi, WifiOff, Globe, Settings, TableProperties, Calculator, 
  ChevronRight, Info, FileSpreadsheet, X, FileText, Download, Edit, 
  Eye, EyeOff, ListFilter, DollarSign, ExternalLink, AlertCircle, 
  TrendingUp, Timer, RotateCw, Microchip, Plug, PlugZap, Lock, Key, 
  Link as LinkIcon, RotateCcw, MapPin, Activity
} from 'lucide-react';

// --- Configuration ---
const MOUSER_API_KEY = '3a89976e-b372-4a90-97c3-977593c1adda'; // REAL API KEY
const HIGH_PRICE_THRESHOLD_TWD = 100; // 單價超過 100 元不多買
const BATCH_SIZE = 10; // CHANGED: 降低批次大小以提高穩定性 (Digi-Key 有時限制較嚴)
const BATCH_COOLDOWN_MS = 15000; // 批次間隔休息 15 秒 (搭配較小的 Batch Size)
const RETRY_DELAY_429_MS = 60000; // 429 錯誤等待 60 秒

// --- FORCE LOCK CONFIGURATION ---
// 這裡強制鎖定網址，完全對應您 Digi-Key 後台的設定
// 這樣不管您用什麼 IP 開網頁，程式送給 Digi-Key 的永遠都是這個正確答案
const FIXED_REDIRECT_URI = "https://localhost:5173/";

// --- Types & Interfaces ---

interface BOMItem {
  id: string;
  originalRow: any[];
  partNumber: string;
  qtyPerBoard: number;
  manufacturer?: string;
  description?: string;
  footprint?: string;
  reference?: string;
  totalUsageQty: number; 
  overageQty: number;    
  buyQty: number;        
  packageType?: string;  
}

interface PriceTier {
  break: number;
  price: number;
}

interface DistributorData {
  name: 'Digi-Key' | 'Mouser';
  sku: string;
  manufacturer: string;
  stock: number;
  leadTimeWeeks: number;
  unitPriceUSD: number; 
  totalPriceUSD: number;
  currency: string;
  url: string;
  tiers: PriceTier[];
  isRealData: boolean;
  matchCount?: number;
  detectedPackage?: string;
  fallbackReason?: string; // 用於儲存 API 失敗的具體原因
}

interface AnalysisResult {
  item: BOMItem;
  digikey: DistributorData | null;
  mouser: DistributorData | null;
  bestOption: 'Digi-Key' | 'Mouser' | 'None';
  status: 'Complete' | 'Loading' | 'Error' | 'No Stock';
  errorMessage?: string;
  errorDetail?: string; 
  highPriceWarning?: boolean;
  remarks?: string;
}

type ColumnType = 'partNumber' | 'qty' | 'manufacturer' | 'description' | 'footprint' | 'reference' | 'digikeyPartNumber' | 'ignore';
type CurrencyMode = 'TWD' | 'USD';

interface ExchangeRates {
    mouser: number;
    digikey: number;
}

const COLUMN_OPTIONS: { value: ColumnType; label: string }[] = [
  { value: 'ignore', label: '略過 (Skip)' },
  { value: 'partNumber', label: '製造商零件編號 (MPN)' },
  { value: 'manufacturer', label: '製造商名稱 (Mfr)' },
  { value: 'digikeyPartNumber', label: 'Digi-Key 零件編號' },
  { value: 'qty', label: '數量 (Qty)' },
  { value: 'reference', label: '參考編碼 (Ref Des)' },
  { value: 'footprint', label: '封裝 (Footprint)' },
  { value: 'description', label: '描述 (Description)' },
];

// --- Helper Functions ---

const delay = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

const calculateOverage = (partNumber: string, description: string = '', footprint: string = ''): { overage: number, type: string } => {
  const text = (partNumber + ' ' + description + ' ' + footprint).toUpperCase();
  if (text.includes('0201')) return { overage: 250, type: '0201' };
  if (text.includes('0402')) return { overage: 200, type: '0402' };
  if (text.includes('0603')) return { overage: 150, type: '0603' };
  if (text.includes('0805')) return { overage: 50, type: '0805' };
  if (text.includes('1206')) return { overage: 25, type: '1206' };
  return { overage: 5, type: '一般' };
};

// --- API Functions ---

const fetchMouserReal = async (partNumber: string, buyQuantity: number, retryCount = 0): Promise<DistributorData | null> => {
  try {
    const targetUrl = `https://api.mouser.com/api/v1/search/partnumber?apiKey=${MOUSER_API_KEY}`;
    const url = `https://corsproxy.io/?${encodeURIComponent(targetUrl)}`;
    
    const response = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
      body: JSON.stringify({
        SearchByPartRequest: { mouserPartNumber: partNumber, partSearchOptions: "Exact" }
      })
    });

    if (response.status === 429) {
        if (retryCount < 1) { 
            console.warn(`[Mouser 429] Rate Limit hit for ${partNumber}. Pausing ${RETRY_DELAY_429_MS}ms...`);
            await delay(RETRY_DELAY_429_MS);
            return fetchMouserReal(partNumber, buyQuantity, retryCount + 1);
        } else {
            throw new Error("RATE_LIMIT");
        }
    }

    if (response.status === 401) throw new Error("AUTH_FAILED");
    if (response.status === 403) throw new Error("PROXY_BLOCK"); 
    if (!response.ok) throw new Error(`HTTP_${response.status}`);

    const data = await response.json();
    if (data.Errors && data.Errors.length > 0) throw new Error(`API_ERR: ${data.Errors[0].Message}`);

    const parts = data?.SearchResults?.Parts;
    const numberOfResult = data?.SearchResults?.NumberOfResult ? parseInt(data.SearchResults.NumberOfResult) : 0;

    if (!parts || parts.length === 0) return null;

    const part = parts[0];
    const stockStr = part.Availability ? part.Availability.replace(/[^0-9]/g, '') : '0';
    const stock = parseInt(stockStr) || 0;
    const leadTimeStr = part.LeadTime ? part.LeadTime.replace(/[^0-9]/g, '') : '0';
    const leadTimeWeeks = parseInt(leadTimeStr) || 0;

    let detectedPackage = '';
    if (part.ProductAttributes && Array.isArray(part.ProductAttributes)) {
        const pkgAttr = part.ProductAttributes.find((attr: any) => 
            attr.AttributeName === "Package / Case" || 
            attr.AttributeName === "Case Code" ||
            attr.AttributeName === "Size Code"
        );
        if (pkgAttr) detectedPackage = pkgAttr.AttributeValue;
    }

    const tiers: PriceTier[] = [];
    if (part.PriceBreaks && Array.isArray(part.PriceBreaks)) {
      part.PriceBreaks.forEach((pb: any) => {
        const qty = parseInt(pb.Quantity);
        const priceStr = pb.Price ? pb.Price.replace(/[^0-9.]/g, '') : '0';
        const price = parseFloat(priceStr);
        if (!isNaN(qty) && !isNaN(price)) tiers.push({ break: qty, price });
      });
    }

    // Sort tiers just in case
    tiers.sort((a, b) => a.break - b.break);

    let unitPrice = 0;
    if (tiers.length > 0) {
      unitPrice = tiers[0].price; 
      for (let i = tiers.length - 1; i >= 0; i--) {
        if (buyQuantity >= tiers[i].break) {
          unitPrice = tiers[i].price;
          break;
        }
      }
    } else { return null; }

    return {
      name: 'Mouser',
      sku: part.MouserPartNumber,
      manufacturer: part.Manufacturer,
      stock: stock,
      leadTimeWeeks: leadTimeWeeks,
      unitPriceUSD: unitPrice,
      totalPriceUSD: Number((unitPrice * buyQuantity).toFixed(4)),
      currency: part.PriceBreaks?.[0]?.Currency || 'USD',
      url: part.ProductDetailUrl || `https://www.mouser.tw/c/?q=${partNumber}`,
      tiers: tiers,
      isRealData: true,
      matchCount: numberOfResult,
      detectedPackage: detectedPackage
    };
  } catch (error) {
    console.error("Mouser API Error:", error);
    throw error;
  }
};

const simulateDigiKeyCall = async (partNumber: string, buyQuantity: number): Promise<DistributorData | null> => {
  return new Promise((resolve) => {
    const latency = 300 + Math.random() * 500;
    setTimeout(() => {
      const hash = partNumber.split('').reduce((a, b) => a + b.charCodeAt(0), 0);
      const isStocked = hash % 10 !== 0; 
      if (!isStocked) { resolve(null); return; }

      const basePrice = (hash % 1000) / 100 + 0.5; 
      const tiers: PriceTier[] = [
        { break: 1, price: basePrice },
        { break: 10, price: basePrice * 0.9 },
        { break: 100, price: basePrice * 0.8 },
        { break: 1000, price: basePrice * 0.65 },
      ];
      let unitPrice = tiers[0].price;
      for (let i = tiers.length - 1; i >= 0; i--) {
        if (buyQuantity >= tiers[i].break) { unitPrice = tiers[i].price; break; }
      }

      resolve({
        name: 'Digi-Key',
        sku: `DK-${partNumber}`,
        manufacturer: 'Simulated Semi',
        stock: Math.floor((hash * 13) % 50000),
        leadTimeWeeks: Math.floor((hash % 20)),
        unitPriceUSD: Number(unitPrice.toFixed(4)),
        totalPriceUSD: Number((unitPrice * buyQuantity).toFixed(4)),
        currency: 'USD',
        url: `https://www.digikey.tw/en/products/result?keywords=${partNumber}`,
        tiers,
        isRealData: false,
        matchCount: 1,
        detectedPackage: ''
      });
    }, latency);
  });
};

const fetchDigiKeyReal = async (partNumber: string, buyQuantity: number, token: string, clientId: string, retryCount = 0): Promise<DistributorData | null> => {
    try {
        const targetUrl = `https://api.digikey.com/products/v4/search/keyword`;
        const url = `https://corsproxy.io/?${encodeURIComponent(targetUrl)}`;

        const response = await fetch(url, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${token}`,
                'X-DIGIKEY-Client-Id': clientId.trim(), 
                'X-DIGIKEY-Locale-Site': 'US', 
                'X-DIGIKEY-Locale-Currency': 'USD'
            },
            body: JSON.stringify({ "Keywords": partNumber, "Limit": 1 })
        });

        // 1. Rate Limiting Logic (Same as Mouser)
        if (response.status === 429) {
            if (retryCount < 2) { // Allow 2 retries
                console.warn(`[DigiKey 429] Rate Limit hit for ${partNumber}. Pausing ${RETRY_DELAY_429_MS}ms...`);
                await delay(RETRY_DELAY_429_MS);
                return fetchDigiKeyReal(partNumber, buyQuantity, token, clientId, retryCount + 1);
            } else {
                throw new Error("RATE_LIMIT_EXCEEDED");
            }
        }

        if (!response.ok) {
            const errText = await response.text();
            if (response.status === 401) throw new Error("DK_AUTH_EXPIRED");
            throw new Error(`Digi-Key API Error: ${response.status} ${errText}`);
        }

        const data = await response.json();
        const product = data.Products?.[0];
        if (!product) return null;

        const stock = product.QuantityAvailable || 0;
        const leadTimeWeeks = product.ManufacturerLeadWeeks ? parseInt(product.ManufacturerLeadWeeks) : 0;
        
        // 2. Improved Pricing Logic: Scan ALL Variations
        // Digi-Key often splits Cut Tape, Tape & Reel, Digi-Reel into separate variations.
        // We need to collect ALL valid tiers from ALL variations to find the true best price for our qty.
        const allTiers: PriceTier[] = [];

        if (product.ProductVariations && Array.isArray(product.ProductVariations)) {
            product.ProductVariations.forEach((variation: any) => {
                if (variation.StandardPricing && Array.isArray(variation.StandardPricing)) {
                    variation.StandardPricing.forEach((p: any) => {
                        const qty = p.BreakQuantity;
                        const price = p.UnitPrice;
                        // Basic validation
                        if (qty > 0 && price > 0) {
                            allTiers.push({ break: qty, price: price });
                        }
                    });
                }
            });
        }

        // Also check root level UnitPrice if no tiers found (rare but possible)
        if (allTiers.length === 0 && product.UnitPrice > 0) {
            allTiers.push({ break: 1, price: product.UnitPrice });
        }

        // Sort tiers by Quantity ASC (Crucial for correct breakdown)
        allTiers.sort((a, b) => a.break - b.break);

        // Remove duplicates (keep lowest price for same qty if any)
        const uniqueTiers: PriceTier[] = [];
        allTiers.forEach(tier => {
            const existing = uniqueTiers.find(t => t.break === tier.break);
            if (existing) {
                if (tier.price < existing.price) existing.price = tier.price;
            } else {
                uniqueTiers.push(tier);
            }
        });

        // Calculate Unit Price based on Buy Quantity
        let unitPrice = 0;
        if (uniqueTiers.length > 0) {
            unitPrice = uniqueTiers[0].price; // Default to lowest break price
            for (let i = uniqueTiers.length - 1; i >= 0; i--) {
                if (buyQuantity >= uniqueTiers[i].break) {
                    unitPrice = uniqueTiers[i].price;
                    break;
                }
            }
        }
        
        let detectedPackage = '';
        if (product.Parameters && Array.isArray(product.Parameters)) {
            const pkgParam = product.Parameters.find((p: any) => p.Parameter === "Package / Case");
            if (pkgParam) detectedPackage = pkgParam.Value;
        }

        return {
            name: 'Digi-Key',
            sku: product.DigiKeyPartNumber,
            manufacturer: product.Manufacturer?.Name || '',
            stock: stock,
            leadTimeWeeks: leadTimeWeeks,
            unitPriceUSD: unitPrice,
            totalPriceUSD: Number((unitPrice * buyQuantity).toFixed(4)),
            currency: 'USD',
            url: product.ProductUrl,
            tiers: uniqueTiers, // Use our collected, sorted tiers
            isRealData: true,
            matchCount: data.ProductsCount,
            detectedPackage: detectedPackage
        };
    } catch (e) {
        console.error("DigiKey Real API Error", e);
        throw e;
    }
};

// --- Components ---

const StatusBadge = ({ status, text }: { status: string, text: string }) => {
  const colors: Record<string, string> = {
    'Complete': 'bg-brand-50 text-brand-600 border-brand-200',
    'Loading': 'bg-slate-50 text-slate-500 border-slate-200',
    'Error': 'bg-red-50 text-red-500 border-red-200',
    'No Stock': 'bg-orange-50 text-orange-500 border-orange-200',
  };
  return (
    <span className={`px-2 py-0.5 rounded text-xs font-medium border ${colors[status] || colors['Error']}`}>
      {status === 'Loading' ? ( <span className="flex items-center gap-1"><RefreshCw className="w-3 h-3 animate-spin" /> 查詢中...</span> ) : text}
    </span>
  );
};

interface DigiKeyConfig { clientId: string; clientSecret: string; redirectUri: string; token: string; tokenExpiry: number; }

interface HeaderProps {
    currency: CurrencyMode;
    setCurrency: (c: CurrencyMode) => void;
    exchangeRates: ExchangeRates;
    setExchangeRates: (r: ExchangeRates) => void;
    digiKeyConfig: DigiKeyConfig;
    onOpenSettings: () => void;
}

const Header = ({ currency, setCurrency, exchangeRates, setExchangeRates, digiKeyConfig, onOpenSettings }: HeaderProps) => (
  <header className="bg-white border-b border-slate-200 p-4 sticky top-0 z-50 shadow-sm">
    <div className="container mx-auto max-w-7xl flex items-center justify-between">
      <div className="flex items-center gap-3">
        <div className="bg-brand-50 p-2 rounded-lg border border-brand-100"><Package className="w-6 h-6 text-brand-600" /></div>
        <div>
          <h1 className="text-xl font-bold text-slate-800 tracking-tight flex items-center gap-2">Smart Wellgiant <span className="text-xs font-normal text-white bg-slate-500 px-1.5 py-0.5 rounded-full">V2.0</span></h1>
          <p className="text-xs text-slate-500 font-medium">智慧採購與 BOM 管理系統</p>
        </div>
      </div>
      <div className="flex items-center gap-4">
        
        {/* Dual Exchange Rate Settings */}
        <div className="hidden md:flex items-center gap-2 bg-slate-50 px-2 py-1 rounded-lg border border-slate-200">
            <div className="flex items-center gap-1 px-2 border-r border-slate-200" title="Mouser 匯率">
                <div className="text-[10px] font-bold text-blue-600 flex items-center gap-0.5"><DollarSign className="w-3 h-3" />M:</div>
                <input type="number" step="0.1" value={exchangeRates.mouser} onChange={(e) => setExchangeRates({...exchangeRates, mouser: parseFloat(e.target.value) || 32.5})} className="w-12 text-xs font-bold text-slate-700 bg-transparent focus:outline-none text-right" />
            </div>
            <div className="flex items-center gap-1 px-2" title="Digi-Key 匯率">
                <div className="text-[10px] font-bold text-red-600 flex items-center gap-0.5"><DollarSign className="w-3 h-3" />D:</div>
                <input type="number" step="0.1" value={exchangeRates.digikey} onChange={(e) => setExchangeRates({...exchangeRates, digikey: parseFloat(e.target.value) || 32.5})} className="w-12 text-xs font-bold text-slate-700 bg-transparent focus:outline-none text-right" />
            </div>
        </div>

        <div className="bg-slate-100 p-1 rounded-lg flex border border-slate-200">
            <button onClick={() => setCurrency('TWD')} className={`px-3 py-1 rounded-md text-xs font-bold transition-all ${currency === 'TWD' ? 'bg-white text-slate-800 shadow-sm' : 'text-slate-400 hover:text-slate-600'}`}>TWD</button>
            <button onClick={() => setCurrency('USD')} className={`px-3 py-1 rounded-md text-xs font-bold transition-all ${currency === 'USD' ? 'bg-white text-brand-600 shadow-sm' : 'text-slate-400 hover:text-slate-600'}`}>USD</button>
        </div>
        <div className="hidden md:flex items-center gap-2 px-3 py-1 bg-blue-50 rounded-full border border-blue-100">
          <div className="relative"><Globe className="w-3 h-3 text-blue-500" /><span className="absolute -top-0.5 -right-0.5 w-1.5 h-1.5 bg-green-500 rounded-full animate-pulse"></span></div>
          <span className="text-xs text-blue-700 font-bold">Mouser: 連線中</span>
        </div>
        <button onClick={onOpenSettings} className={`flex items-center gap-2 px-3 py-1.5 rounded-lg border transition-all ${digiKeyConfig.token ? 'bg-red-50 border-red-200 text-red-700 hover:bg-red-100' : 'bg-slate-50 border-slate-200 text-slate-500 hover:bg-slate-100'}`}>
            {digiKeyConfig.token ? (<><PlugZap className="w-4 h-4 text-red-600" /><span className="text-xs font-bold">Digi-Key: 已連線</span></>) : (<><Plug className="w-4 h-4" /><span className="text-xs font-bold">Digi-Key: 設定</span></>)}
        </button>
      </div>
    </div>
  </header>
);

const App = () => {
  const [step, setStep] = useState<1 | 2 | 3>(1); 
  const [parsedRows, setParsedRows] = useState<any[][]>([]);
  const [columnMapping, setColumnMapping] = useState<ColumnType[]>([]);
  const [fileName, setFileName] = useState<string>("");
  const [currency, setCurrency] = useState<CurrencyMode>('TWD');
  
  // CHANGED: Split Exchange Rates
  const [exchangeRates, setExchangeRates] = useState<ExchangeRates>({ mouser: 32.5, digikey: 32.5 });
  
  const [projectSets, setProjectSets] = useState<number>(100); 
  const [results, setResults] = useState<AnalysisResult[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [cooldownTime, setCooldownTime] = useState(0); 
  const [corsError, setCorsError] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [showSettings, setShowSettings] = useState(false);
  const [isTesting, setIsTesting] = useState(false); 

  const [dkConfig, setDkConfig] = useState<DigiKeyConfig>({
      clientId: '', clientSecret: '', redirectUri: FIXED_REDIRECT_URI, token: '', tokenExpiry: 0
  });

  useEffect(() => {
      const stored = localStorage.getItem('dk_config');
      if (stored) {
          const parsed = JSON.parse(stored);
          setDkConfig({ ...parsed, redirectUri: FIXED_REDIRECT_URI });
      }
  }, []);

  const saveDkConfig = (newConfig: Partial<DigiKeyConfig>) => {
      const updated = { ...dkConfig, ...newConfig, redirectUri: FIXED_REDIRECT_URI };
      setDkConfig(updated);
      localStorage.setItem('dk_config', JSON.stringify(updated));
  };

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    const code = params.get('code');
    
    if (code && dkConfig.clientId && dkConfig.clientSecret) {
        window.history.replaceState({}, document.title, window.location.pathname);
        const exchangeToken = async () => {
            try {
                const redirectUri = FIXED_REDIRECT_URI;
                const tokenUrl = `https://api.digikey.com/v1/oauth2/token`;
                const proxyUrl = `https://corsproxy.io/?${encodeURIComponent(tokenUrl)}`;
                const cleanClientId = dkConfig.clientId.trim();
                const cleanClientSecret = dkConfig.clientSecret.trim();

                const formData = new URLSearchParams();
                formData.append('grant_type', 'authorization_code');
                formData.append('code', code);
                formData.append('redirect_uri', redirectUri);
                formData.append('client_id', cleanClientId);
                formData.append('client_secret', cleanClientSecret);
                
                const res = await fetch(proxyUrl, {
                    method: 'POST', 
                    headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, 
                    body: formData
                });
                
                const data = await res.json();
                if (data.access_token) {
                    saveDkConfig({ 
                        token: data.access_token, 
                        tokenExpiry: Date.now() + (data.expires_in * 1000),
                        clientId: cleanClientId,
                        clientSecret: cleanClientSecret
                    });
                    setShowSettings(true);
                    alert("Digi-Key 連線成功！");
                } else {
                    console.error("Token Exchange Failed:", data);
                    alert("連線失敗：" + (data.error_description || data.ErrorMessage || "請確認 ID/Secret 是否正確"));
                }
            } catch (e) { 
                console.error(e);
                alert("連線過程發生錯誤，請檢查網頁 Console"); 
            }
        };
        exchangeToken();
    }
  }, [dkConfig.clientId, dkConfig.clientSecret]); 

  useEffect(() => {
    const fetchRate = async () => {
        try {
            const res = await fetch('https://api.exchangerate-api.com/v4/latest/USD');
            const data = await res.json();
            if (data?.rates?.TWD) {
                // Initial load: set both to same rate
                setExchangeRates({ mouser: data.rates.TWD, digikey: data.rates.TWD });
            }
        } catch (e) { console.warn("Failed to fetch exchange rate"); }
    };
    fetchRate();
  }, []);

  const getMappedColumnLabel = (type: ColumnType) => {
    const idx = columnMapping.findIndex(c => c === type);
    if (idx === -1) return "未設定";
    return parsedRows[0]?.[idx] || `第 ${idx + 1} 欄`;
  };

  const handleRetryFailed = () => {
    const failedItems = results.filter(r => r.status === 'Error').map(r => r.item);
    if (failedItems.length > 0) runAnalysis(failedItems, true);
  };

  const testDigiKeyConnection = async () => {
    if (!dkConfig.token) return;
    setIsTesting(true);
    try {
        const result = await fetchDigiKeyReal("NE555", 1, dkConfig.token, dkConfig.clientId);
        if (result) {
            alert(`測試成功！\nAPI 回應正常。\n\n抓取到商品：${result.sku}\n庫存：${result.stock}`);
        } else {
            alert("測試失敗：API 回傳空值。\n可能原因：搜尋不到商品或權限範圍不足。");
        }
    } catch (e: any) {
        alert(`測試失敗！發生錯誤：\n${e.message}\n\n請檢查 Client ID 權限或是否過期。`);
    } finally {
        setIsTesting(false);
    }
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target?.result;
      if (!data) return;
      try {
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rawRows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' }) as any[][];
        const validRows = rawRows.filter(r => r && r.length > 0 && r.some((c: any) => c !== null && c !== ''));
        if (validRows.length > 0) {
            const maxCols = validRows.reduce((max, row) => Math.max(max, row.length), 0);
            const normalizedRows = validRows.map(row => {
                const newRow = [...row];
                while (newRow.length < maxCols) newRow.push('');
                return newRow;
            });
            setParsedRows(normalizedRows);
            setColumnMapping(new Array(maxCols).fill('ignore'));
            setStep(2);
        } else { alert("檔案是空的"); }
      } catch (err) { alert("檔案讀取失敗"); }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDragOver = (e: React.DragEvent) => { e.preventDefault(); e.stopPropagation(); };
  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault(); e.stopPropagation();
    if (e.dataTransfer.files?.[0] && fileInputRef.current) {
       const dt = new DataTransfer(); dt.items.add(e.dataTransfer.files[0]);
       fileInputRef.current.files = dt.files;
       handleFileUpload({ target: { files: dt.files } } as any);
    }
  };

  const handleConfirmMapping = () => {
    if (!columnMapping.includes('partNumber') || !columnMapping.includes('qty')) {
      alert("請至少指定「製造商零件編號」與「數量」欄位！");
      return;
    }
    const mapIdx = (type: ColumnType) => columnMapping.findIndex(c => c === type);
    const items: BOMItem[] = parsedRows.slice(1).map((row, idx) => {
      const partNumber = mapIdx('partNumber') !== -1 ? String(row[mapIdx('partNumber')] || '').trim() : '';
      const qtyPerBoard = parseInt(String(row[mapIdx('qty')] || '').replace(/[^0-9]/g, '')) || 0;
      const manufacturer = mapIdx('manufacturer') !== -1 ? String(row[mapIdx('manufacturer')] || '').trim() : '';
      const description = mapIdx('description') !== -1 ? String(row[mapIdx('description')] || '').trim() : '';
      const footprint = mapIdx('footprint') !== -1 ? String(row[mapIdx('footprint')] || '').trim() : '';
      const reference = mapIdx('reference') !== -1 ? String(row[mapIdx('reference')] || '').trim() : '';
      
      const totalUsageQty = qtyPerBoard * projectSets;
      const { overage, type } = calculateOverage(partNumber, description, footprint);
      return {
        id: `item-${idx}`, originalRow: row, partNumber: partNumber || 'UNKNOWN', qtyPerBoard,
        manufacturer, description, footprint, reference, totalUsageQty, overageQty: overage,
        buyQty: totalUsageQty + overage, packageType: type
      };
    }).filter(i => i.partNumber !== 'UNKNOWN' && i.partNumber !== '' && i.qtyPerBoard > 0);
    setStep(3);
    runAnalysis(items);
  };

  const processSingleItem = async (item: BOMItem): Promise<AnalysisResult> => {
      let mouserData = null, digiData = null, errorMsg = undefined, remarks = '';
      try {
        const fetchMouser = fetchMouserReal(item.partNumber, item.buyQty).catch(e => {
            if (e.message.includes('Failed to fetch')) { setCorsError(true); throw new Error("CORS_BLOCK"); }
            throw e;
        });
        const fetchDigiKey = dkConfig.token 
            ? fetchDigiKeyReal(item.partNumber, item.buyQty, dkConfig.token, dkConfig.clientId).catch(e => {
                console.warn("DK API Fail, falling back to sim", e);
                const errorDetail = e.message || "Unknown Error";
                const isAuthError = errorDetail.includes('401') || errorDetail.includes('DK_AUTH_EXPIRED');
                if (isAuthError) saveDkConfig({ token: '' }); 
                
                return simulateDigiKeyCall(item.partNumber, item.buyQty).then(simData => {
                    if (simData) {
                        return { 
                            ...simData, 
                            isRealData: false, 
                            fallbackReason: isAuthError ? 'Auth Fail (401)' : `${errorDetail}` 
                        };
                    }
                    return null;
                });
            })
            : simulateDigiKeyCall(item.partNumber, item.buyQty);

        const [mRes, dRes] = await Promise.all([fetchMouser, fetchDigiKey]);
        mouserData = mRes; digiData = dRes;

        if (!mouserData && !digiData) remarks = '無庫存';
        else {
            if (mouserData && mouserData.stock < item.buyQty) remarks += `Mouser 庫存不足; `;
            if (digiData && digiData.stock < item.buyQty) remarks += `DK 庫存不足; `;
        }
        
        if (digiData && !digiData.isRealData && dkConfig.token) {
             remarks = (remarks ? remarks + "; " : "") + "API 錯誤(轉模擬)";
        }

      } catch (e: any) { errorMsg = e.message || "未知錯誤"; remarks = `${errorMsg}`; }

      return {
        item, digikey: digiData, mouser: mouserData, bestOption: 'None', 
        status: errorMsg ? 'Error' : (!mouserData && !digiData) ? 'No Stock' : 'Complete',
        errorMessage: errorMsg, remarks: remarks.trim()
      };
  };

  const runAnalysis = async (itemsToProcess: BOMItem[], isRetry = false) => {
    setIsProcessing(true); setCorsError(false);
    let currentResults = [...results];
    if (!isRetry) {
         currentResults = itemsToProcess.map(item => ({ item, digikey: null, mouser: null, bestOption: 'None', status: 'Loading', remarks: '' }));
         setResults(currentResults);
    } else {
         const idsToRetry = new Set(itemsToProcess.map(i => i.id));
         currentResults = currentResults.map(r => idsToRetry.has(r.item.id) ? { ...r, status: 'Loading' } : r);
         setResults(currentResults);
    }

    for (let i = 0; i < itemsToProcess.length; i += BATCH_SIZE) {
         if (i > 0) {
             for (let t = BATCH_COOLDOWN_MS / 1000; t > 0; t--) { setCooldownTime(Math.ceil(t)); await delay(1000); }
             setCooldownTime(0);
         }
         const batch = itemsToProcess.slice(i, i + BATCH_SIZE);
         const batchResults = await Promise.all(batch.map(item => processSingleItem(item)));
         setResults(prev => {
             const next = [...prev];
             batchResults.forEach(res => {
                 const idx = next.findIndex(r => r.item.id === res.item.id);
                 if (idx !== -1) next[idx] = calculateSingleItemCost(res, projectSets, exchangeRates);
             });
             return next;
         });
    }
    setIsProcessing(false);
  };

  const getPriceForQty = (data: DistributorData, qty: number) => {
    if (!data.tiers || data.tiers.length === 0) return 0;
    let price = data.tiers[0].price;
    for (let i = data.tiers.length - 1; i >= 0; i--) { if (qty >= data.tiers[i].break) { price = data.tiers[i].price; break; } }
    return price;
  };

  // CHANGED: Accept ExchangeRates object
  const calculateSingleItemCost = (res: AnalysisResult, sets: number, rates: ExchangeRates): AnalysisResult => {
     const totalUsageQty = res.item.qtyPerBoard * sets;
     const detected = res.mouser?.detectedPackage || res.digikey?.detectedPackage || '';
     const { overage, type } = calculateOverage(res.item.partNumber, res.item.description, res.item.footprint + ' ' + detected);
     let overageQty = overage;
     let buyQty = totalUsageQty + overageQty;

     let mUnit = res.mouser ? getPriceForQty(res.mouser, buyQty) : 0;
     let dUnit = res.digikey ? getPriceForQty(res.digikey, buyQty) : 0;
     
     // CHANGED: Use specific rates for threshold check
     let highPriceWarning = false;
     if ((mUnit > 0 && mUnit * rates.mouser > HIGH_PRICE_THRESHOLD_TWD) || (dUnit > 0 && dUnit * rates.digikey > HIGH_PRICE_THRESHOLD_TWD)) {
         highPriceWarning = true; overageQty = 0; buyQty = totalUsageQty; 
         if (res.mouser) mUnit = getPriceForQty(res.mouser, buyQty);
         if (res.digikey) dUnit = getPriceForQty(res.digikey, buyQty);
     }

     let newMouser = res.mouser ? { ...res.mouser, unitPriceUSD: mUnit, totalPriceUSD: Number((mUnit * buyQty).toFixed(4)) } : null;
     let newDigikey = res.digikey ? { ...res.digikey, unitPriceUSD: dUnit, totalPriceUSD: Number((dUnit * buyQty).toFixed(4)) } : null;
     let best: 'Digi-Key' | 'Mouser' | 'None' = 'None';
     if (newDigikey && newMouser) best = newDigikey.totalPriceUSD < newMouser.totalPriceUSD ? 'Digi-Key' : 'Mouser';
     else if (newDigikey) best = 'Digi-Key';
     else if (newMouser) best = 'Mouser';

     let remarks = res.remarks || '';
     if (highPriceWarning && !remarks.includes('高價保護')) remarks = remarks ? `${remarks}; 高價保護` : '高價保護';
     return { ...res, item: { ...res.item, totalUsageQty, overageQty, buyQty, packageType: type }, mouser: newMouser, digikey: newDigikey, bestOption: best, highPriceWarning, remarks };
  };

  const handleSetChange = (newSets: number) => {
      setProjectSets(newSets);
      if (step === 3 && results.length > 0) {
          const reCalc = results.map(r => calculateSingleItemCost(r, newSets, exchangeRates));
          setResults(reCalc);
      }
  };
  
  // New handler for Exchange Rates update
  const handleRateChange = (newRates: ExchangeRates) => {
      setExchangeRates(newRates);
      if (step === 3 && results.length > 0) {
          const reCalc = results.map(r => calculateSingleItemCost(r, projectSets, newRates));
          setResults(reCalc);
      }
  };

  const handleExport = () => {
    if (results.length === 0) return;
    const exportData = results.map((r, index) => {
        // CHANGED: Export uses specific rates
        const calcPrice = (usd: number, rate: number) => currency === 'TWD' ? Number((usd * rate).toFixed(3)) : Number(usd.toFixed(4));
        const calcTotal = (usd: number, rate: number) => currency === 'TWD' ? Number((usd * rate).toFixed(0)) : Number(usd.toFixed(4));
        
        const mUnit = r.mouser ? calcPrice(r.mouser.unitPriceUSD, exchangeRates.mouser) : 0;
        const mTotal = r.mouser ? calcTotal(r.mouser.totalPriceUSD, exchangeRates.mouser) : 0;
        const dUnit = r.digikey ? calcPrice(r.digikey.unitPriceUSD, exchangeRates.digikey) : 0;
        const dTotal = r.digikey ? calcTotal(r.digikey.totalPriceUSD, exchangeRates.digikey) : 0;
        let bestCost = 0;
        if (r.bestOption === 'Mouser') bestCost = mTotal;
        else if (r.bestOption === 'Digi-Key') bestCost = dTotal;
        return {
            "序號": index + 1, "料號": r.item.partNumber, "購買數量": r.item.buyQty,
            [`Mouser 單價`]: r.mouser ? mUnit : '-', [`Mouser 總價`]: r.mouser ? mTotal : '-',
            [`Digi-Key 單價`]: r.digikey ? dUnit : '-', [`Digi-Key 總價`]: r.digikey ? dTotal : '-',
            "最佳廠商": r.bestOption, [`預估成本`]: bestCost || '-', "備註": r.remarks
        };
    });
    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "BOM");
    XLSX.writeFile(wb, `Smart_Wellgiant_${currency}.xlsx`);
  };

  const handleDigiKeyLogin = () => {
      if (!dkConfig.clientId) { alert("請先輸入 Client ID"); return; }
      const url = `https://api.digikey.com/v1/oauth2/authorize?response_type=code&client_id=${dkConfig.clientId.trim()}&redirect_uri=${encodeURIComponent(FIXED_REDIRECT_URI)}`;
      window.location.href = url;
  };

  const formatPrice = (usd: number, vendor: 'mouser' | 'digikey') => {
      if (currency === 'TWD') { 
          const rate = vendor === 'mouser' ? exchangeRates.mouser : exchangeRates.digikey;
          const twd = usd * rate; 
          return `NT$ ${twd.toFixed(3).replace(/\B(?=(\d{3})+(?!\d))/g, ",")}`; 
      }
      return `$${usd.toFixed(4)}`;
  };

  const totalCostUSD = useMemo(() => {
    let total = 0;
    results.forEach(r => { if (r.bestOption === 'Digi-Key' && r.digikey) total += r.digikey.totalPriceUSD; else if (r.bestOption === 'Mouser' && r.mouser) total += r.mouser.totalPriceUSD; });
    return total;
  }, [results]);
  
  // APPROX Total Cost in TWD (Mixed Rates)
  const totalCostTWD = useMemo(() => {
    let total = 0;
    results.forEach(r => { 
        if (r.bestOption === 'Digi-Key' && r.digikey) total += r.digikey.totalPriceUSD * exchangeRates.digikey; 
        else if (r.bestOption === 'Mouser' && r.mouser) total += r.mouser.totalPriceUSD * exchangeRates.mouser; 
    });
    return total;
  }, [results, exchangeRates]);

  const isRedirectUriMatching = true; 

  return (
    <div className="min-h-screen font-sans pb-20">
      <Header currency={currency} setCurrency={setCurrency} exchangeRates={exchangeRates} setExchangeRates={handleRateChange} digiKeyConfig={dkConfig} onOpenSettings={() => setShowSettings(true)} />

      {showSettings && (
          <div className="fixed inset-0 bg-black/50 z-[100] flex items-center justify-center p-4 backdrop-blur-sm">
              <div className="bg-white rounded-xl shadow-2xl max-w-lg w-full overflow-hidden border border-slate-200 animate-fade-in-up">
                  <div className="bg-slate-800 p-4 flex justify-between items-center text-white">
                      <h3 className="font-bold flex items-center gap-2"><PlugZap className="w-5 h-5 text-red-400" /> Digi-Key 連線設定</h3>
                      <button onClick={() => setShowSettings(false)} className="hover:bg-slate-700 p-1 rounded"><X className="w-5 h-5" /></button>
                  </div>
                  <div className="p-6">
                      <div className="mb-6 bg-blue-50 p-3 rounded-lg border border-blue-100 text-sm text-blue-800">
                          <div className="font-bold mb-1 flex items-center gap-2"><Info className="w-4 h-4"/> 1. 設定回調網址 (OAuth Callback)：</div>
                          <div className="mt-2 mb-2 p-2 bg-slate-200/50 rounded border border-slate-300 text-xs break-all">
                                <div className="font-bold text-slate-500 mb-1 flex items-center gap-1"><Lock className="w-3 h-3"/> 系統強制鎖定 (System Locked):</div>
                                <div className="font-mono text-slate-700 select-all font-bold">{FIXED_REDIRECT_URI}</div>
                          </div>
                          <div className="mt-1 text-[10px] text-slate-500">* 此網址已鎖定以防止錯誤。請確認 Digi-Key 後台的 <span className="font-bold">OAuth Callback</span> 也是填寫此網址。</div>
                      </div>
                      <div className="space-y-4">
                          <div><label className="block text-xs font-bold text-slate-500 uppercase mb-1">Client ID</label><div className="relative"><Key className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" /><input type="text" className="w-full pl-9 pr-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-red-200 outline-none font-mono text-sm" value={dkConfig.clientId} onChange={e => saveDkConfig({ clientId: e.target.value })} placeholder="Paste Client ID here" /></div></div>
                          <div><label className="block text-xs font-bold text-slate-500 uppercase mb-1">Client Secret</label><div className="relative"><Lock className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" /><input type="password" className="w-full pl-9 pr-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-red-200 outline-none font-mono text-sm" value={dkConfig.clientSecret} onChange={e => saveDkConfig({ clientSecret: e.target.value })} placeholder="Paste Client Secret here" /></div></div>
                      </div>
                      <div className="mt-8">
                          {dkConfig.token ? (
                              <div className="flex flex-col gap-3">
                                  <div className="bg-green-50 border border-green-200 text-green-700 p-3 rounded-lg flex items-center gap-2 text-sm font-bold justify-center"><CheckCircle2 className="w-5 h-5" /> 已成功連線至 Digi-Key</div>
                                  <div className="grid grid-cols-2 gap-2">
                                     <button onClick={testDigiKeyConnection} disabled={isTesting} className="py-2 bg-blue-50 text-blue-700 hover:bg-blue-100 border border-blue-200 rounded font-bold text-sm flex items-center justify-center gap-2">{isTesting ? <RefreshCw className="w-4 h-4 animate-spin"/> : <Activity className="w-4 h-4"/>} 測試連線 (Test)</button>
                                     <button onClick={() => saveDkConfig({ token: '', tokenExpiry: 0 })} className="py-2 bg-white text-slate-400 hover:text-red-500 border border-slate-200 hover:border-red-200 rounded text-sm font-bold">中斷連線</button>
                                  </div>
                              </div>
                          ) : (
                              <button onClick={handleDigiKeyLogin} disabled={!dkConfig.clientId || !dkConfig.clientSecret} className="w-full py-3 bg-red-600 hover:bg-red-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white font-bold rounded-lg shadow-lg shadow-red-200 flex items-center justify-center gap-2 transition-all"><PlugZap className="w-5 h-5" /> 授權並連線 Digi-Key</button>
                          )}
                      </div>
                  </div>
              </div>
          </div>
      )}

      <main className="container mx-auto p-4 md:p-8 max-w-7xl">
        <div className="flex items-center justify-center mb-8">
            <div className={`flex items-center gap-2 ${step >= 1 ? 'text-brand-600 font-bold' : 'text-slate-300'}`}><div className="w-8 h-8 rounded-full border-2 border-current flex items-center justify-center">1</div><span>上傳 BOM</span></div><div className={`w-12 h-0.5 mx-2 ${step >= 2 ? 'bg-brand-600' : 'bg-slate-200'}`}></div>
            <div className={`flex items-center gap-2 ${step >= 2 ? 'text-brand-600 font-bold' : 'text-slate-300'}`}><div className="w-8 h-8 rounded-full border-2 border-current flex items-center justify-center">2</div><span>欄位對應</span></div><div className={`w-12 h-0.5 mx-2 ${step >= 3 ? 'bg-brand-600' : 'bg-slate-200'}`}></div>
            <div className={`flex items-center gap-2 ${step >= 3 ? 'text-brand-600 font-bold' : 'text-slate-300'}`}><div className="w-8 h-8 rounded-full border-2 border-current flex items-center justify-center">3</div><span>智能比價</span></div>
        </div>

        {step === 1 && (
          <div className="max-w-4xl mx-auto animate-fade-in-up">
            <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-6 md:p-8">
              <div className="flex flex-col md:flex-row justify-between items-start md:items-center mb-8 gap-4">
                 <div><h2 className="text-2xl font-bold text-slate-800 flex items-center gap-2"><FileSpreadsheet className="w-6 h-6 text-brand-500" /> 上傳 BOM 表</h2><p className="text-slate-500 mt-1">支援 .xlsx, .xls, .csv 格式。系統將自動辨識欄位。</p></div>
                 <div className="bg-brand-50 rounded-lg p-4 flex items-center gap-4 border border-brand-100">
                    <div className="bg-white p-2 rounded-md shadow-sm"><Settings className="w-5 h-5 text-brand-600" /></div>
                    <div><label className="block text-xs font-bold text-brand-800 uppercase tracking-wide mb-1">生產套數</label><div className="flex items-center gap-2"><input type="number" min="1" value={projectSets} onChange={(e) => setProjectSets(Math.max(1, parseInt(e.target.value) || 1))} className="w-24 px-2 py-1 text-lg font-bold text-slate-700 bg-white border border-brand-200 rounded focus:outline-none focus:ring-2 focus:ring-brand-400" /><span className="text-sm text-brand-600">套</span></div></div>
                 </div>
              </div>
              <div className="w-full h-64 border-2 border-dashed border-slate-300 rounded-xl bg-slate-50 hover:bg-brand-50 hover:border-brand-300 transition-all cursor-pointer flex flex-col items-center justify-center group relative" onDragOver={handleDragOver} onDrop={handleDrop} onClick={() => fileInputRef.current?.click()}>
                <input type="file" ref={fileInputRef} className="hidden" accept=".xlsx,.xls,.csv" onChange={handleFileUpload} />
                <div className="bg-white p-4 rounded-full shadow-sm mb-4 group-hover:scale-110 transition-transform"><Upload className="w-8 h-8 text-brand-500" /></div><p className="text-lg font-medium text-slate-600 group-hover:text-brand-700">點擊上傳 或 將檔案拖曳至此</p>
              </div>
              {fileName && (<div className="mt-4 p-3 bg-green-50 border border-green-200 rounded-lg flex items-center justify-between animate-fade-in-up"><div className="flex items-center gap-2"><FileText className="w-5 h-5 text-green-600" /><span className="text-green-800 font-medium">{fileName}</span></div><span className="text-xs text-green-600">讀取成功</span></div>)}
            </div>
          </div>
        )}

        {step === 2 && (
          <div className="max-w-full mx-auto animate-fade-in-up px-4">
            <div className="mb-6 bg-slate-800 text-white rounded-xl p-4 shadow-lg flex flex-wrap gap-6 items-center border border-slate-700">
                <div className="flex items-center gap-2 text-slate-300 text-sm font-bold border-r border-slate-600 pr-4"><ListFilter className="w-5 h-5" /> 目前設定:</div>
                <div className="flex items-center gap-2 text-sm"><span className="text-brand-300 font-bold">MPN 料號:</span><span className="bg-slate-700 px-2 py-0.5 rounded border border-slate-600">{getMappedColumnLabel('partNumber')}</span></div>
                <div className="flex items-center gap-2 text-sm"><span className="text-green-300 font-bold">Qty 數量:</span><span className="bg-slate-700 px-2 py-0.5 rounded border border-slate-600">{getMappedColumnLabel('qty')}</span></div>
            </div>
            <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-6">
                <div className="flex justify-between items-center mb-6">
                    <div><h2 className="text-xl font-bold text-slate-800 flex items-center gap-2"><TableProperties className="w-5 h-5 text-brand-500" /> 請選擇對應的欄位資料</h2></div>
                    <div className="flex gap-3"><button onClick={() => setStep(1)} className="px-4 py-2 text-slate-500 hover:bg-slate-50 border hover:border-slate-200 rounded-lg flex items-center gap-2"><ArrowLeft className="w-4 h-4" /> 返回</button><button onClick={handleConfirmMapping} className="bg-brand-600 hover:bg-brand-700 text-white font-bold py-2 px-6 rounded-lg shadow-lg shadow-brand-200 flex items-center gap-2">開始分析 <ArrowRight className="w-4 h-4" /></button></div>
                </div>
                <div className="overflow-x-auto border border-slate-200 rounded-lg shadow-inner">
                    <table className="w-full text-left border-collapse table-fixed">
                        <thead>
                            <tr className="bg-slate-50">
                                <th className="p-3 w-16 border-b border-r border-slate-200 text-center text-xs text-slate-400 bg-slate-100">列</th>
                                {parsedRows[0]?.map((_, idx) => (
                                    <th key={`select-${idx}`} className={`p-2 border-b border-r border-slate-200 w-[200px] min-w-[200px] align-top transition-colors ${columnMapping[idx] !== 'ignore' ? 'bg-brand-50' : 'bg-slate-50'}`}>
                                        <div className="flex flex-col gap-1">
                                            <span className={`text-[10px] uppercase font-bold mb-1 ${columnMapping[idx] !== 'ignore' ? 'text-brand-600' : 'text-slate-400'}`}>第 {idx + 1} 欄</span>
                                            <div className="relative">
                                                <select value={columnMapping[idx]} onChange={(e) => { const newMap = [...columnMapping]; newMap[idx] = e.target.value as ColumnType; setColumnMapping(newMap); }} className={`w-full text-sm pl-3 pr-8 py-2 rounded border appearance-none cursor-pointer focus:outline-none focus:ring-2 focus:ring-brand-400 transition-all ${columnMapping[idx] !== 'ignore' ? 'bg-white border-brand-500 text-brand-700 font-bold shadow-md ring-1 ring-brand-200' : 'bg-slate-50 border-slate-200 text-slate-400 hover:bg-white'}`}>
                                                    {COLUMN_OPTIONS.map(opt => <option key={opt.value} value={opt.value}>{opt.label}</option>)}
                                                </select>
                                                <div className="absolute right-2 top-1/2 -translate-y-1/2 pointer-events-none"><ChevronRight className={`w-4 h-4 rotate-90 transition-colors ${columnMapping[idx] !== 'ignore' ? 'text-brand-500' : 'text-slate-300'}`} /></div>
                                            </div>
                                        </div>
                                    </th>
                                ))}
                            </tr>
                            <tr className="bg-white">
                                <th className="p-3 border-b border-r border-slate-200 text-center text-xs text-slate-400 font-normal bg-slate-50">1</th>
                                {parsedRows[0]?.map((header, idx) => (<th key={`header-${idx}`} className={`p-3 border-b border-r border-slate-200 text-xs font-bold overflow-hidden text-ellipsis whitespace-nowrap transition-colors ${columnMapping[idx] !== 'ignore' ? 'text-brand-800 bg-brand-50/50' : 'text-slate-400 bg-slate-50/50 opacity-60'}`}>{header}</th>))}
                            </tr>
                        </thead>
                        <tbody>
                            {parsedRows.slice(1, 6).map((row, rIdx) => (
                                <tr key={rIdx} className="border-b border-slate-100 hover:bg-slate-50">
                                    <td className="p-3 text-center text-xs text-slate-400 border-r border-slate-200 bg-slate-50/30">{rIdx + 2}</td>
                                    {row.map((cell: any, cIdx: number) => (<td key={cIdx} className={`p-3 text-sm border-r border-slate-100 truncate transition-all ${columnMapping[cIdx] !== 'ignore' ? 'text-slate-800 font-medium bg-brand-50/10' : 'text-slate-300 opacity-40 bg-slate-50/30'}`}>{cell}</td>))}
                                </tr>
                            ))}
                        </tbody>
                    </table>
                </div>
            </div>
          </div>
        )}

        {step === 3 && (
          <div className="animate-fade-in-up">
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-6">
                <div className="bg-white p-5 rounded-xl border border-slate-200 shadow-sm flex flex-col justify-between group hover:border-brand-300 transition-colors"><div className="text-xs text-slate-500 font-bold uppercase mb-1 flex items-center gap-2"><Settings className="w-3 h-3" /> 調整專案規模</div><div className="flex items-center gap-2"><input type="number" min="1" value={projectSets} onChange={(e) => handleSetChange(Math.max(1, parseInt(e.target.value) || 1))} className="w-full text-3xl font-bold text-brand-600 bg-transparent border-b-2 border-slate-100 focus:border-brand-500 focus:outline-none transition-colors" /><span className="text-sm font-medium text-slate-400 whitespace-nowrap">套</span></div></div>
                <div className="bg-white p-5 rounded-xl border border-slate-200 shadow-sm"><div className="text-xs text-slate-500 font-bold uppercase mb-1">BOM 項目數</div><div className="text-2xl font-bold text-slate-800">{results.length} <span className="text-sm font-normal text-slate-400">項</span></div></div>
                <div className="md:col-span-2 bg-gradient-to-r from-brand-600 to-brand-800 p-5 rounded-xl shadow-lg shadow-brand-200 text-white relative overflow-hidden">
                    <div className="relative z-10 flex flex-col items-start h-full justify-between">
                        <div className="w-full">
                            <div className="text-xs text-brand-100 font-bold uppercase mb-1 flex items-center gap-2"><Calculator className="w-4 h-4" /> 預估總採購金額 {currency === 'TWD' ? '(TWD)' : '(USD)'}</div>
                            <div className="text-3xl font-bold font-mono tracking-tight">{currency === 'TWD' ? `NT$ ${totalCostTWD.toFixed(0).replace(/\B(?=(\d{3})+(?!\d))/g, ",")}` : `$${totalCostUSD.toFixed(2)}`}</div>
                            {currency === 'TWD' && (<div className="text-xs text-brand-200 mt-2 opacity-80">(已套用個別匯率: M={exchangeRates.mouser}, D={exchangeRates.digikey})</div>)}
                            {currency === 'USD' && (<div className="text-xs text-brand-200 mt-1 opacity-80">(以即時匯率換算約 NT$ {totalCostTWD.toFixed(0)})</div>)}
                        </div>
                        <div className="absolute right-0 bottom-0 flex gap-2"><button onClick={() => { setStep(1); setFileName(""); }} className="bg-white/10 hover:bg-white/20 text-white px-3 py-2 rounded-lg text-sm font-medium backdrop-blur-sm transition-colors flex items-center gap-2"><RefreshCw className="w-4 h-4" /> 重來</button></div>
                    </div>
                    <ShoppingCart className="absolute right-[-20px] top-[-20px] w-32 h-32 text-white opacity-10" />
                </div>
            </div>

            <div className="flex justify-between items-center mb-4">
                 <div className="flex items-center gap-3">
                     {cooldownTime > 0 && (<div className="animate-pulse bg-orange-100 text-orange-700 px-3 py-1.5 rounded-lg flex items-center gap-2 text-sm font-bold border border-orange-200"><Timer className="w-4 h-4 animate-spin-slow" /> 冷卻倒數中... 剩餘 {cooldownTime} 秒</div>)}
                     {results.some(r => r.status === 'Error') && !isProcessing && (<button onClick={handleRetryFailed} className="bg-red-100 hover:bg-red-200 text-red-700 px-3 py-2 rounded-lg border border-red-200 text-sm font-bold transition-colors flex items-center gap-2"><RotateCw className="w-4 h-4" /> 僅重試異常項目</button>)}
                 </div>
                 <button onClick={handleExport} disabled={results.length === 0} className="bg-green-600 hover:bg-green-700 text-white px-4 py-2 rounded-lg shadow-md flex items-center gap-2 font-bold transition-all disabled:opacity-50 disabled:cursor-not-allowed"><Download className="w-4 h-4" /> 匯出 Excel 報表</button>
            </div>

            {corsError && (<div className="mb-6 bg-red-50 border border-red-200 p-4 rounded-lg flex items-start gap-3"><AlertTriangle className="w-5 h-5 text-red-500 shrink-0 mt-0.5" /><div><h3 className="font-bold text-red-700">瀏覽器安全阻擋 (CORS Error)</h3><p className="text-sm text-red-600 mt-1">瀏覽器阻擋了連線。請安裝 <span className="underline font-bold">"Allow CORS"</span> 擴充功能。</p></div></div>)}

            <div className="bg-white rounded-xl border border-slate-200 overflow-hidden shadow-sm">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 text-slate-500 text-xs font-bold uppercase border-b border-slate-200">
                      <th className="p-4 w-12 text-center">#</th><th className="p-4 w-64">零件資訊</th><th className="p-4 w-40 bg-slate-100/50 border-l border-slate-200">用量 (Auto)</th>
                      <th className={`p-4 w-40 border-l border-slate-200 ${dkConfig.token ? 'text-red-800 bg-red-50/30' : 'text-slate-400 bg-slate-50/30'}`}>Digi-Key {dkConfig.token ? '(Real)' : '(Sim)'}</th>
                      <th className="p-4 w-40 border-l border-slate-200 text-blue-800 bg-blue-50/30">Mouser (Real)</th>
                      <th className="p-4 border-l border-slate-200 text-center w-24">建議</th><th className="p-4 border-l border-slate-200 w-48">備註</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {results.map((row, idx) => (
                      <tr key={row.item.id} className="hover:bg-slate-50 transition-colors group">
                        <td className="p-4 text-center text-slate-400 text-xs">{idx + 1}</td>
                        <td className="p-4"><div className="font-bold text-slate-800 group-hover:text-brand-600 transition-colors">{row.item.partNumber}</div><div className="text-xs text-slate-500 mt-1 flex flex-col gap-0.5">{row.item.manufacturer && <span className="font-medium">{row.item.manufacturer}</span>}<div className="flex flex-wrap gap-1">{row.item.description && <span className="text-slate-400">{row.item.description}</span>}{row.item.footprint && <span className="text-slate-400 bg-slate-100 px-1 rounded">{row.item.footprint}</span>}{row.mouser?.detectedPackage && <span className="text-blue-500 bg-blue-50 border border-blue-100 px-1 rounded flex items-center gap-0.5" title="Mouser 偵測"><Microchip className="w-2.5 h-2.5" />{row.mouser.detectedPackage}</span>}{row.digikey?.detectedPackage && <span className="text-red-500 bg-red-50 border border-red-100 px-1 rounded flex items-center gap-0.5" title="Digi-Key 偵測"><Microchip className="w-2.5 h-2.5" />{row.digikey.detectedPackage}</span>}</div>{row.item.reference && <span className="text-slate-400 italic text-[10px]">{row.item.reference}</span>}</div></td>
                        <td className="p-4 bg-slate-50/50 border-l border-slate-200 font-mono text-sm"><div className="flex justify-between items-center mb-1"><span className="text-slate-400 text-xs">總用量:</span><span className="text-slate-700 font-bold">{row.item.totalUsageQty}</span></div><div className="flex justify-between items-center mb-1 text-xs"><span className="text-slate-400 flex items-center gap-1">損耗<span className="px-1 rounded bg-slate-200 text-slate-600 text-[9px]">{row.item.packageType}</span></span><span className={`font-medium ${row.highPriceWarning ? 'text-slate-400 line-through' : 'text-amber-600'}`}>+{row.item.overageQty}</span></div><div className="border-t border-slate-200 mt-1 pt-1 flex justify-between items-center"><span className="text-xs font-bold text-brand-700">購買:</span><div className="text-right"><span className="font-bold text-brand-700 text-base">{row.item.buyQty}</span>{row.highPriceWarning && <div className="text-[9px] text-red-500 flex items-center justify-end gap-0.5" title="單價過高，取消損耗"><AlertTriangle className="w-2 h-2" /></div>}</div></div></td>
                        <td className={`p-4 border-l border-slate-200 relative ${row.bestOption === 'Digi-Key' ? 'bg-red-50/50' : ''}`}>{row.digikey ? (<div><a href={row.digikey.url} target="_blank" rel="noreferrer" className="absolute top-2 right-2 text-slate-300 hover:text-red-500 transition-colors"><ExternalLink className="w-3 h-3" /></a><div className="flex flex-col gap-1 mt-1"><div className="flex items-baseline justify-between gap-2"><span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">單價</span><span className="font-bold text-slate-800 text-sm">{formatPrice(row.digikey.unitPriceUSD, 'digikey')}</span></div><div className="flex items-baseline justify-between gap-2 border-t border-slate-200 pt-1"><span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">總價</span><span className="font-bold text-slate-900 text-sm">{formatPrice(row.digikey.totalPriceUSD, 'digikey')}</span></div></div><div className="mt-2 flex gap-1">{dkConfig.token && !row.digikey.isRealData ? (<span className="text-[10px] px-1.5 py-0.5 rounded border border-red-200 bg-red-100 text-red-700 font-bold flex items-center gap-1 cursor-help" title={row.digikey.fallbackReason || "未知錯誤"}><AlertTriangle className="w-3 h-3"/> API 異常</span>) : (<span className={`text-[10px] px-1.5 py-0.5 rounded border ${row.digikey.stock >= row.item.buyQty ? 'border-green-200 bg-green-50 text-green-700' : 'border-red-200 bg-red-50 text-red-700'}`}>庫存: {row.digikey.stock}</span>)}</div></div>) : ( <StatusBadge status={row.status === 'Loading' ? 'Loading' : 'No Stock'} text="無庫存" /> )}</td>
                        <td className={`p-4 border-l border-slate-200 relative ${row.bestOption === 'Mouser' ? 'bg-blue-50/50' : ''}`}>{row.errorMessage && !row.mouser ? (<div className="text-xs text-red-500 flex flex-col gap-1"><div className="flex items-center gap-1 font-bold"><AlertTriangle className="w-3 h-3"/> {row.errorMessage}</div></div>) : row.mouser ? (<div><a href={row.mouser.url} target="_blank" rel="noreferrer" className="absolute top-2 right-2 text-slate-300 hover:text-blue-500 transition-colors"><ExternalLink className="w-3 h-3" /></a><div className="flex flex-col gap-1 mt-1"><div className="flex items-baseline justify-between gap-2"><span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">單價</span><span className="font-bold text-slate-800 text-sm">{formatPrice(row.mouser.unitPriceUSD, 'mouser')}</span></div><div className="flex items-baseline justify-between gap-2 border-t border-slate-200 pt-1"><span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">總價</span><span className="font-bold text-slate-900 text-sm">{formatPrice(row.mouser.totalPriceUSD, 'mouser')}</span></div></div><div className="mt-2 flex gap-1"><span className={`text-[10px] px-1.5 py-0.5 rounded border ${row.mouser.stock >= row.item.buyQty ? 'border-green-200 bg-green-50 text-green-700' : 'border-red-200 bg-red-50 text-red-700'}`}>庫存: {row.mouser.stock}</span></div></div>) : ( <StatusBadge status={row.status === 'Loading' ? 'Loading' : 'No Stock'} text="未找到" /> )}</td>
                        <td className="p-4 border-l border-slate-200 text-center">{row.status === 'Loading' ? (<div className="h-2 w-12 bg-slate-200 rounded animate-pulse mx-auto"></div>) : row.bestOption !== 'None' ? (<div className="flex flex-col items-center"><span className={`px-3 py-1 rounded-full text-xs font-bold text-white mb-1 shadow-sm ${row.bestOption === 'Digi-Key' ? 'bg-red-600' : 'bg-blue-600'}`}>{row.bestOption}</span></div>) : ( <span className="text-xs text-slate-400">無法判定</span> )}</td>
                        <td className="p-4 border-l border-slate-200 text-xs text-slate-500">{row.remarks ? <span className="bg-slate-100 text-slate-600 px-2 py-1 rounded border border-slate-200 inline-block">{row.remarks}</span> : '-'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
};

export default App;
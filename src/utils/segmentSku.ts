// /utils/segmentSku.ts

export interface SegmentedSkuResult {
    productName: string;
    packagingDetail: string;
}

export function segmentSku(sku_th: string): SegmentedSkuResult {
    if (!sku_th || typeof sku_th !== 'string') {
        return { productName: '', packagingDetail: '' };
    }

    const trimmedSku = sku_th.trim();
    const units = ['กป', 'ขวด', 'มล', 'กก', 'ก\\.', 'ก', 'ชิ้น', 'แพ็ค', 'กล่อง', 'ซอง', 'ลัง', 'นิ้ว', 'ล\\.', 'ล', 'ม\\.', 'ม', 'ซม', 'ตร'];
    const separators = ['x', 'X', '\\*']; 
    const unitGroup = units.join('|');
    const sepGroup = separators.join('');
    
    // Pattern A: Complex [Number][Unit][Separator][Number/PackAbbr]
    const patternA = new RegExp(
        `(\\s*[\\d\\.,]+\\s*(?:${unitGroup})\\s*[${sepGroup}]\\s*[\\d\\.,]+(?:${unitGroup}|\\s*)\\s*)$`,
        'i'
    );

    // Pattern B: [Number][Unit] at the end
    const patternB = new RegExp(
        `(\\s*[\\d\\.,]+\\s*(?:${unitGroup}))\\s*$`,
        'i'
    );
    
    // Pattern C: Price/Weight per Unit (FIX for "กก. ละ")
    const patternC = new RegExp(
        `(\\s*(?:กก\\s*\\.\\s*ละ|กก\\s*ละ|กิโล\\s*ละ|\\s*ละ|ต่อ\\s*กก|Per\\s*Kg)\\s*)$`,
        'i'
    );
    
    // Test Patterns
    let match = trimmedSku.match(patternA);
    if (!match) { match = trimmedSku.match(patternB); }
    if (!match) { match = trimmedSku.match(patternC); }
    
    if (match) {
        const packagingDetail = match[0].trim();
        const splitIndex = trimmedSku.length - match[0].length;
        let productName = trimmedSku.substring(0, splitIndex).trim();
        
        // Handle cases like "สตรอเบอรี่ กก. ละ" where productName becomes empty after separation
        if (productName.length === 0 && splitIndex > 0) {
            const lastSpaceIndex = trimmedSku.lastIndexOf(' ', splitIndex - 1);
            if (lastSpaceIndex !== -1) {
                productName = trimmedSku.substring(0, lastSpaceIndex).trim();
                return { 
                    productName: productName, 
                    packagingDetail: trimmedSku.substring(lastSpaceIndex).trim() 
                };
            }
        }
        
        if (productName.length === 0) {
             return { productName: trimmedSku, packagingDetail: '' };
        }

        return { productName, packagingDetail };
    }

    return { productName: trimmedSku, packagingDetail: '' };
}
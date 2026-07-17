const { connect } = require('puppeteer-real-browser');
const StealthPlugin = require('puppeteer-extra-plugin-stealth');
const { url1 } = require('./urls');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const delay = ms => new Promise(resolve => setTimeout(resolve, ms));
const validListings = [];
const collectedURLs = new Set();
const excelFile = path.join(__dirname, 'muabanNet.xlsx');
let browserInstance = null;

function formatDateForExcel(dateText) {
    const today = new Date();
    const yesterday = new Date(today);
    yesterday.setDate(yesterday.getDate() - 1);

    const format = d => `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;

    if (dateText.includes("hôm nay") || dateText.includes("giờ") || dateText.includes("phút")) {
        return format(today);
    } else if (dateText.includes("hôm qua")) {
        return format(yesterday);
    }
    return dateText;
}

async function combineExcelData(newData, excelFilePath) {
    try {
        let existingData = [];
        if (fs.existsSync(excelFilePath)) {
            const workbook = XLSX.readFile(excelFilePath);
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            existingData = XLSX.utils.sheet_to_json(sheet);
            console.log(`📊 Tìm thấy ${existingData.length} tin đã có trong Excel`);
        }

        const existingURLs = new Set(existingData.map(d => d.URL));
        const uniqueNew = newData.filter(d => !existingURLs.has(d.URL));
        console.log(`📊 Từ ${newData.length} tin mới, ${uniqueNew.length} tin là duy nhất`);
        
        return [...existingData, ...uniqueNew];
    } catch (error) {
        console.error(`❌ Error combining Excel data: ${error.message}`);
        // If there's an error, just return the new data
        return newData;
    }
}

async function saveToExcel(validListings, excelFile) {
    try {
        // Format data for Excel
        const excelData = validListings.map(item => ({
            'Date': item.Date,
            'Location': item.Location,
            'URL': item.URL
        }));

        // Combine with existing data
        const combinedData = await combineExcelData(excelData, excelFile);

        // Create a new workbook and worksheet
        const workbook = XLSX.utils.book_new();
        const worksheet = XLSX.utils.json_to_sheet(combinedData);

        // Add worksheet to workbook
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Valid Listings');

        // Set column widths for better readability
        const columnWidths = [
            { wch: 25 },  // Date column
            { wch: 40 },  // Location column
            { wch: 75 }   // URL column (wide enough for long URLs)
        ];
        worksheet['!cols'] = columnWidths;

        // Write to file
        XLSX.writeFile(workbook, excelFile);
        console.log(`📊 Exported ${combinedData.length} listings (${validListings.length} new + ${combinedData.length - validListings.length} existing) to Excel: ${excelFile}`);
        return true;
    } catch (error) {
        console.error(`❌ Failed to create Excel file: ${error.message}`);
        return false;
    }
}
// ...existing code...

async function main() {
    console.log('🚀 Khởi động browser...');
    
    const { browser, page } = await connect({
        headless: false,
        args: [
            '--no-sandbox',
            '--disable-setuid-sandbox',
            '--disable-web-security',
            '--disable-features=IsolateOrigins,site-per-process'
        ],
        customConfig: {},
        turnstile: true,
        connectOption: {
            defaultViewport: null
        },
        disableXvfb: true,
        ignoreAllFlags: false,
        plugins: [StealthPlugin()]
    });
    browserInstance = browser;
    
    console.log('✅ Browser đã khởi động');
    
    // 🔧 TỐI ƯU 1: Chờ page load hoàn toàn trước Cloudflare check
    console.log('🌐 Đang truy cập trang web...');
    let retries = 3;
    let pageLoaded = false;
    
    while (retries > 0 && !pageLoaded) {
        try {
            await page.goto(url1, { 
                waitUntil: 'networkidle2',
                timeout: 90000 
            });
            
            // 🔧 TỐI ƯU 2: Chờ lâu hơn và check nhiều lần
            pageLoaded = true;
            console.log('✅ Trang đã load');
            
        } catch (e) {
            retries--;
            console.error(`❌ Lỗi khi tải trang (còn ${retries} lần thử): ${e.message}`);
            if (retries === 0) {
                await browser.close();
                throw e;
            }
            await delay(5000);
        }
    }

    try {
        await delay(5000);
        
        // Debug: log page info
        
        // Tìm listing cards với nhiều selector hơn
        let listSelector = '[class*="sc-2h9t67-0"], [class*="sc-c7upxc-0"]';
        let listElements = [];
        
        try {
            await page.waitForSelector(listSelector, { timeout: 30000 });
            listElements = await page.$$(listSelector);
        } catch (e) {
            console.log('⚠️ Selector 1 không tìm thấy, thử fallback...');
        }
        
        if (listElements.length === 0) {
            const fallbackSelectors = [
                'div[class*="kJdyOs"]',
                'div[class*="jCIFHe"]',
                'div[class*="bpkgBW"]',
                'div[class*="sc-2h9t67"]',
                'div[class*="sc-c7upxc"]',
                'a[class="over"]',
                'a.over'
            ];
            
            for (const selector of fallbackSelectors) {
                try {
                    await page.waitForSelector(selector, { timeout: 5000 });
                    listElements = await page.$$(selector);
                    if (listElements.length > 0) {
                        listSelector = selector;
                        console.log(`✅ Tìm thấy ${listElements.length} items với selector: ${selector}`);
                        break;
                    }
                } catch (e) {
                    // selector not found, try next
                }
            }
        }
        
        if (listElements.length === 0) {
            console.log('❌ Không tìm thấy listing cards. Debug HTML:');
            const debugHTML = await page.evaluate(() => {
                const main = document.querySelector('main, [role="main"], .sc-q9qagu, section');
                return main ? main.innerHTML.substring(0, 1000) : document.body.innerHTML.substring(0, 1000);
            });
            console.log(debugHTML);
            await browser.close();
            throw new Error('Không tìm thấy listing cards');
        }
        
        console.log(`✅ Tìm thấy ${listElements.length} listing cards`);
    } catch (e) {
        console.error('❌ Lỗi khi tìm listings:', e.message);
        await browser.close();
        throw e;
    }

    let currentPage = 1;
    let consecutiveNoRecentPages = 0;
    let hasFoundRecentBefore = false;

    // Hàm kiểm tra bài viết có hợp lệ không (click vào detail page)
    async function checkListingFromDetail(detailUrl, dateRaw, locationRaw) {
        try {
            await page.goto(detailUrl, { waitUntil: 'domcontentloaded', timeout: 60000 });
            await delay(2000);

            const bodyText = await page.evaluate(() => document.body.innerText);

            // Kiểm tra "khách hàng thân thiết" gần tên người đăng (không phải footer)
            const hasKHTT = await page.evaluate(() => {
                const text = document.body.innerText;
                const idx = text.indexOf('Khách hàng thân thiết');
                if (idx === -1) return false;
                // Chỉ check nếu ở nửa trên của trang (badge ở gần tên người đăng)
                // Footer "Khách hàng thân thiết" ở cuối trang
                return idx < text.length * 0.5;
            });
            
            if (hasKHTT) {
                console.log(`  ❌ Bỏ qua - có "Khách hàng thân thiết"`);
                return false;
            }

            // Tìm link "trang cá nhân"
            const hasTrangCaNhan = bodyText.includes('Trang cá nhân') || bodyText.includes('trang cá nhân');

            if (!hasTrangCaNhan) {
                // Không có trang cá nhân → lấy bài
                console.log(`  ✅ Không có "Trang cá nhân" → Lấy bài`);
                return true;
            }

            // Có trang cá nhân → click vào để xem số bài
            const trangCaNhanLink = await page.evaluate(() => {
                const links = Array.from(document.querySelectorAll('a'));
                for (const link of links) {
                    if (link.innerText.includes('Trang cá nhân') || link.innerText.includes('trang cá nhân')) {
                        return link.href;
                    }
                }
                // Thử tìm element chứa text
                const elements = Array.from(document.querySelectorAll('*'));
                for (const el of elements) {
                    if (el.innerText === 'Trang cá nhân' || el.innerText === 'trang cá nhân') {
                        const parentLink = el.closest('a');
                        if (parentLink) return parentLink.href;
                    }
                }
                return null;
            });

            if (!trangCaNhanLink) {
                console.log(`  ⚠️ Không tìm được link trang cá nhân → Bỏ qua`);
                return false;
            }

            // Vào trang cá nhân để đếm số bài
            await page.goto(trangCaNhanLink, { waitUntil: 'domcontentloaded', timeout: 60000 });
            await delay(2000);

            const soBaiDang = await page.evaluate(() => {
                // Đếm số bài viết trên trang cá nhân
                const listings = document.querySelectorAll('[class*="sc-2h9t67-0"], [class*="sc-c7upxc-0"]');
                if (listings.length > 0) return listings.length;
                
                // Fallback: đếm các card bài viết
                const cards = document.querySelectorAll('[class*="kJdyOs"], [class*="jCIFHe"], [class*="bpkgBW"]');
                return cards.length;
            });

            console.log(`  👤 Trang cá nhân có ${soBaiDang} bài đăng`);

            if (soBaiDang <= 3) {
                console.log(`  ✅ ${soBaiDang} bài ≤ 3 → Lấy bài`);
                return true;
            } else {
                console.log(`  ❌ ${soBaiDang} bài > 3 → Bỏ qua`);
                return false;
            }

        } catch (err) {
            console.log(`  ⚠️ Lỗi khi check detail: ${err.message}`);
            return false;
        }
    }

    try {
        while (true) {
            console.log(`📄 Trang ${currentPage}`);

            // Bước 1: Thu thập TẤT CẢ data từ trang trước (không navigate)
            const rawItems = await page.evaluate(() => {
                const cards = document.querySelectorAll('[class*="sc-2h9t67-0"], [class*="sc-c7upxc-0"], [class*="kJdyOs"], [class*="jCIFHe"], [class*="bpkgBW"]');
                return Array.from(cards).map(card => {
                    const linkEl = card.querySelector('a.over');
                    return {
                        link: linkEl ? linkEl.href : null,
                        text: card.innerText
                    };
                });
            });

            console.log(`🔍 Số tin trên trang: ${rawItems.length}`);

            let foundRecentPost = false;
            let validInThisPage = 0;

            // Bước 2: Lọc danh sách hợp lệ
            const candidates = [];
            for (const [index, item] of rawItems.entries()) {
                if (!item.link || collectedURLs.has(item.link)) continue;

                let dateRaw = null;
                if (item.text.includes('Hôm nay') || item.text.includes('hôm nay')) {
                    dateRaw = 'hôm nay';
                } else if (item.text.includes('hôm qua') || item.text.includes('Hôm qua')) {
                    dateRaw = 'hôm qua';
                } else if (item.text.includes('giờ trước')) {
                    const hourMatch = item.text.match(/(\d+)\s*giờ/);
                    dateRaw = hourMatch ? `${hourMatch[1]} giờ trước` : 'giờ trước';
                } else if (item.text.includes('phút trước')) {
                    const minMatch = item.text.match(/(\d+)\s*phút/);
                    dateRaw = minMatch ? `${minMatch[1]} phút trước` : 'phút trước';
                }
                if (!dateRaw) continue;

                const isToday = dateRaw.includes('hôm nay') || dateRaw.includes('giờ') || dateRaw.includes('phút');
                const isYesterday = dateRaw.includes('hôm qua');
                if (!isToday && !isYesterday) continue;
                foundRecentPost = true;

                // Get location - tìm tên quận trong card
                let locationRaw = null;
                const districts = ['cầu giấy', 'đống đa', 'ba đình', 'bắc từ liêm', 'nam từ liêm', 'tây hồ', 'hoàng mai', 'hai bà trưng', 'thanh xuân', 'hà đông', 'hoàn kiếm'];
                const textLower = item.text.toLowerCase();
                for (const d of districts) {
                    if (textLower.includes(d)) {
                        locationRaw = d;
                        break;
                    }
                }
                if (!locationRaw) continue;

                candidates.push({ link: item.link, dateRaw, locationRaw });
            }

            console.log(`📋 Tìm thấy ${candidates.length} tin ứng viên`);

            // Bước 3: Check chi tiết từng ứng viên
            for (const [index, candidate] of candidates.entries()) {
                try {
                    console.log(`\n🔗 Item ${index + 1}/${candidates.length}: Đang check chi tiết...`);

                    const isValid = await checkListingFromDetail(candidate.link, candidate.dateRaw, candidate.locationRaw);

                    // Navigate lại trang danh sách
                    await page.goto(url1, { waitUntil: 'domcontentloaded', timeout: 60000 });
                    await delay(2000);

                    if (!isValid) continue;

                    validListings.push({
                        Date: formatDateForExcel(candidate.dateRaw),
                        Location: candidate.locationRaw,
                        URL: candidate.link
                    });

                    collectedURLs.add(candidate.link);
                    validInThisPage++;
                    console.log(`  ✅ Hợp lệ: ${candidate.locationRaw} - ${candidate.dateRaw}`);

                } catch (err) {
                    console.log(`🔥 Lỗi item ${index}: ${err.message}`);
                    try {
                        await page.goto(url1, { waitUntil: 'domcontentloaded', timeout: 60000 });
                        await delay(2000);
                    } catch (e) {}
                }
            }

            console.log(`\n📊 Trang ${currentPage}: ${validInThisPage} tin hợp lệ | Tổng: ${validListings.length}`);

            if (foundRecentPost) {
                consecutiveNoRecentPages = 0;
                hasFoundRecentBefore = true;
            } else {
                if (hasFoundRecentBefore) {
                    consecutiveNoRecentPages++;
                    console.log(`⚠️ Không có bài mới: ${consecutiveNoRecentPages}/15 trang.`);
                    if (consecutiveNoRecentPages >= 15) {
                        console.log('🛑 Dừng crawl.');
                        break;
                    }
                }
            }

            // Chuyển trang
            await delay(2000);
            
            const currentUrl = page.url();
            const nextPageNumber = currentPage + 1;
            let nextPageUrl = null;

            if (currentUrl.includes('page=')) {
                nextPageUrl = currentUrl.replace(/page=\d+/, `page=${nextPageNumber}`);
            } else if (currentUrl.includes('?')) {
                nextPageUrl = `${currentUrl}&page=${nextPageNumber}`;
            } else {
                nextPageUrl = `${currentUrl}?page=${nextPageNumber}`;
            }

            try {
                await page.goto(nextPageUrl, { 
                    waitUntil: 'domcontentloaded', 
                    timeout: 60000 
                });
                
                const newItemCount = await page.evaluate(() => {
                    return document.querySelectorAll('[class*="sc-2h9t67-0"], [class*="sc-c7upxc-0"], [class*="kJdyOs"], [class*="jCIFHe"], [class*="bpkgBW"]').length;
                });
                if (newItemCount === 0) {
                    console.log('✅ Hết trang.');
                    break;
                }
                
                currentPage++;
                await delay(1000);
                
            } catch (error) {
                console.log(`❌ Không thể chuyển trang: ${error.message}`);
                break;
            }
        }

    } catch (mainError) {
        console.error(`💥 Lỗi crawl: ${mainError.message}`);
        
        if (validListings.length > 0) {
            console.log(`💾 Lưu ${validListings.length} tin...`);
            await saveToExcel(validListings, excelFile);
        }
        
        await browser.close();
        throw mainError;
    }

    // Save to Excel file
    await saveToExcel(validListings, excelFile);

    await browser.close();
}

main()
  .catch(async err => {
    console.error('💥 Lỗi chính:', err.message);

    if (validListings.length > 0) {
        console.log(`💾 Lưu ${validListings.length} tin...`);
        await saveToExcel(validListings, excelFile);
    }
  });

// Bắt Ctrl+C để lưu file trước khi thoát
let exiting = false;
process.on('SIGINT', () => {
    if (exiting) return;
    exiting = true;
    console.log('\n⚠️ Đang dừng tool...');
    if (validListings.length > 0) {
        console.log(`💾 Lưu ${validListings.length} tin vào Excel...`);
        try {
            const excelData = validListings.map(item => ({
                Date: item.Date,
                Location: item.Location,
                URL: item.URL
            }));
            let combinedData = [];
            if (fs.existsSync(excelFile)) {
                const workbook = XLSX.readFile(excelFile);
                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                combinedData = XLSX.utils.sheet_to_json(sheet);
            }
            const existingURLs = new Set(combinedData.map(d => d.URL));
            const uniqueNew = excelData.filter(d => !existingURLs.has(d.URL));
            combinedData = [...combinedData, ...uniqueNew];
            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.json_to_sheet(combinedData);
            XLSX.utils.book_append_sheet(wb, ws, 'Valid Listings');
            ws['!cols'] = [{ wch: 25 }, { wch: 40 }, { wch: 75 }];
            XLSX.writeFile(wb, excelFile);
            console.log(`✅ Đã lưu ${combinedData.length} tin vào ${excelFile}`);
        } catch (err) {
            console.error(`❌ Lỗi lưu file: ${err.message}`);
        }
    }
    // Đóng browser
    if (browserInstance) {
        browserInstance.close();
    }
    setTimeout(() => process.exit(0), 1000);
});
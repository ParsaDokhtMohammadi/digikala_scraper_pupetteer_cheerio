import puppeteer from "puppeteer";
import * as cheerio from "cheerio"
import * as XLSX from "xlsx"


const searchParam = "laptop"
const url = `https://www.digikala.com/search/?q=${searchParam}`


function saveToExcel(data, filename = `${searchParam}_products.xlsx`) {

    const formatted = data.map(item => ({
        Title: item.title,
        Link: item.link,
        Price:item.price,
        image:item.image
    }))

    const worksheet = XLSX.utils.json_to_sheet(formatted)
    const workbook = XLSX.utils.book_new()


    const colWidths = Object.keys(formatted[0]).map(key => {
        const maxLength = Math.max(
            key.length,
            ...formatted.map(row => (row[key] ? row[key].toString().length : 0))
        )
        return { wch: maxLength + 2 } 
    })

    worksheet["!cols"] = colWidths

    XLSX.utils.book_append_sheet(workbook, worksheet, `${searchParam}_Results`)
    XLSX.writeFile(workbook, filename)
}

async function fetchData() {
    let products = []
    const browser = await puppeteer.launch({
        headless: false,
        executablePath: "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe"
    })
    const page = await browser.newPage()
    await page.goto(url,{waitUntil:"networkidle2"})
    const content = await page.content()
    //this will get html from CSR sites
    const $ = cheerio.load(content)
    $("article.product-list_ProductList__item__LiiNI")
    .each((index,element)=>{
       const productCard = $(element)
       const link = productCard.find("a").attr("href")
       const image = productCard.find("picture source").attr("srcset")
       const price = productCard.find('span[data-testid="price-final"]').text()
       const title = productCard.find("h3").text()
       products.push({
        title,link,image,price
       })
    })
    saveToExcel(products)
    await browser.close()
}

fetchData()
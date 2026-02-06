saya ingin membuat website html base dengan mengambil data dari mdb atau ms access. 
dimana pada file ms access memiliki 3 buat tabel seperti berikut: 
- XJ_TestResult_Product
- XJ_TestResult_TestItem
- XJ_TestResult_TestItemChild

dengan memiliki structure collom seperti berikut.
- XJ_TestResult_Product
  - value [0] = ID
  - value [1] = StationNumber
  - value [2] = SerialNumber

- XJ_TestResult_TestItem
  - value [0] = ID
  - value [1] = XJ_TestResult_Product.ID
  - value [3] = isTest
  - value [5] = result
  - value [6] = testName
  - value [7] = starttest
  - value [8] = endTest

- XJ_TestResult_TestItemChild
  - value [0] = XJ_TestResult_TestItem.ID
  - value [2] = testItemChild
  - value [3] = isTest
  - value [4] = result
  - value [5] = testChildName
  - value [6] = starttest
  - value [7] = endTest
  - value [10] - value [30] = value testing

untuk urutan relasinya seperti berikut: 
XJ_TestResult_Product -> (one to many) XJ_TestResult_TestItem -> (one to many) XJ_TestResult_TestItemChild

jadi 1 product memiliki beberapa testItem dan 1 testItem memiliki beberapa testItemChild.

karena testItemChild memiliki beberapa item testing jadi tidak semua value dari 10 sampai 30 ada nilainya semua. berikut mapping berdasarkan testChildNamenya.

- [596]单相走字试验 menggunakan value [10] - [30]
- [596]单相起动试验 menggunakan value [10] - [20]
- [596]单相潜动试验 menggunakan value [10] - [15]

bisa siapkan dahulu untuk namanya bagian mappingnya jadi value10, value11 dst nanti saya yang akan isi nama valuenya

bisnis logicnya seperti berikut: 
- menulis serial number product
- memilih file mdbnya
- query berdasarkan serial number productnya dan akan menampilkan test item sesuai serial numbernya. 
- kemudian pilih test item dan muncul datanya sesuai dengan mappingChild yang ada dan banyaknya jika ada 5 data di itemChild akan keluar 5 data dengan card berbeda

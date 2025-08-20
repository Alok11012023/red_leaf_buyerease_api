//cbmUnit=1 for Cm
//cbmUnit=2 for inch


var cbmUnit = 2;
function setupControlsCM() {
    cbmUnit = 1;
    calculateCBM()
}
function setupControlsCF() {
    cbmUnit = 2;
    calculateCBM()
}
function ge(a) {
    return document.getElementById(a)
}
function noCartons(b, c) {
    var e = Array(Array(c[0], c[1], c[2]), Array(c[0], c[2], c[1]), Array(c[1], c[0], c[2]), Array(c[1], c[2], c[0]), Array(c[2], c[0], c[1]), Array(c[2], c[1], c[0]));
    var d = new Array(-1, 0);
    for (i = 0; i < 6; i++) {
        var a = Math.floor(b[0] / e[i][0]) * Math.floor(b[1] / e[i][1]) * Math.floor(b[2] / e[i][2]);
        if (d[0] == -1) {
            d[0] = a
        }
        else {
            d[0] = Math.min(a, d[0])
        } d[1] = Math.max(a, d[1])
    }
    return d
}
function calculateCBM() {
    var n = 0;
    var g = 0;
    var p = 0;
    var k = 0;
    var l = 0;
    var j = 0;
    var u = "";
    var r = 0;
    var v = 0;
    var a = 0;
    var o = 0;
    var d = false;
    var b = false;
    var s = false;
    var q = false;
    var e = false;
    var c = false;
    if (isNaN(ge("txtOPDimn0").value)) {
        n = 0
    } 
    else {
        n = parseFloat(ge("txtOPDimn0").value)
    }
    if (isNaN(ge("txtOPDimn1").value)) {
        g = 0
    }
    else {
        g = parseFloat(ge("txtOPDimn1").value)
    }
    if (isNaN(ge("txtOPDimn2").value)) {
        p = 0
    }
    else {
        p = parseFloat(ge("txtOPDimn2").value)
    }
    if (isNaN(ge("txtOQty").value)) {
        ge("txtOQty").value = 1
    }
    k = parseFloat(ge("txtOQty").value);
    if (cbmUnit == 2) {
        n = n * 2.54; g = g * 2.54; p = p * 2.54
    }
    l = Math.round(n * g * p * 0.00353 * k) / 100; j = Math.round(n * g * p * k / 10000) / 100;

    if (isNaN(ge("txtOWt").value)) {
        ge("txtOWt").value = 0
    }
    var f = ge("txtOWt").value;
    if (cbmUnit == 2) {
        f = f * 0.45359237
    }
    r = Math.round(k * f * 10) / 10;
    v = Math.round(n * g * p * k / 500) / 10;
    a = Math.round(k * f * 22.0462) / 10; 
    o = Math.round(n * g * p * k * 22.0462 / 5000) / 10;
//    ge("txtkgweight").value = r.toString();
//    ge("txtlbweight").value = a.toString();
//    if (v > r) {
//        ge("txtkgvolweight").value = v.toString();
//        ge("txtlbvolweight").value = o.toString()
//    }
//    else {
//        ge("txtkgvolweight").value = "".toString();
//        ge("txtlbvolweight").value = "".toString()
//    }
    var h = Math.max(n, g, p);
    var t;
    if (h == n) {
        t = (g + p) * 2 + n
    }
    else {
        if (h == g) {
            t = (n + p) * 2 + g
        }
        else {
            t = (n + g) * 2 + p
        }
    }
    d = (t > 330 || h > 274);
    b = (f > 68);
    e = h > 120;
    c = f > 70;
    s = h > 152;
    q = f > 31;

    if ((n > 0) && (g > 0) && (p > 0)) {
        var m = noCartons(Array(589, 228, 233), Array(n, g, p));
        if ((m[0] > 0) && (m[1] > 0)) {
            ge("txt20min").value = m[0];
            ge("txt20max").value = m[1]
        }
        else {
            ge("txt20min").value = "".toString(); 
            ge("txt20max").value = "".toString()
       }
        var m = noCartons(Array(1193, 228, 233), Array(n, g, p));
        if ((m[0] > 0) && (m[1] > 0)) {
            ge("txt40min").value = m[0];
            ge("txt40max").value = m[1]
        }
        else {
            ge("txt40min").value = "".toString();
            ge("txt40max").value = "".toString()
        }
        var m = noCartons(Array(1193, 228, 259), Array(n, g, p));
        if ((m[0] > 0) && (m[1] > 0)) {
            ge("txt40hcmin").value = m[0];
            ge("txt40hcmax").value = m[1]
        }
        else {
            ge("txt40hcmin").value = "".toString();
            ge("txt40hcmax").value = "".toString();
        }
    }
    calculteBlncCbm();
}
function calculteBlncCbm() {
    
    var l = ge("txtOPDimn0").value;
    var h = ge("txtOPDimn1").value;
    var w = ge("txtOPDimn2").value;
    var cbm20 = roundfloat(ge("hdCBM20").value,2);
    var cbm40 = roundfloat(ge("hdCBM40").value,2);
    var cbm40HQ = roundfloat(ge("hdCBM40HQ").value, 2);

    var totalDevident = ge("txtOCBM").value;
    var totalQty = ge("txtOQty").value;
    if (cbmUnit == 2) {
        var blnc20 = (cbm20*0.061) - (totalDevident*totalQty);
        var Blnc40 =(cbm40*0.061)  - (totalDevident * totalQty);
        if (blnc20 < 0) { alert('Master Pack CBM is greater than 20 FT container cubic capacity!! ');blnc20 = 0; }
        if (Blnc40 < 0) { alert('Master Pack CBM is greater than 40 FT container cubic capacity!!'); Blnc40 = 0; }
        ge("txt20BlncCBM").value = parseFloat(blnc20).toFixed(2);
        ge("txt40BlncCBM").value = parseFloat(Blnc40).toFixed(2);
        
    }
    if (cbmUnit == 1) {
        var blnc20 = cbm20 - (totalDevident * totalQty);
        var Blnc40 = cbm40 - (totalDevident * totalQty);
        if (blnc20 < 0) { alert('Master Pack CBM is greater than 20 FT container cubic capacity!! '); blnc20 = 0; }
        if (Blnc40 < 0) { alert('Master Pack CBM is greater than 40 FT container cubic capacity!!'); Blnc40 = 0; }
        ge("txt20BlncCBM").value = parseFloat(blnc20).toFixed(2);
        ge("txt40BlncCBM").value = parseFloat(Blnc40).toFixed(2);

    }
 }
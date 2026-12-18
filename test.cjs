const assert=require('node:assert/strict');
const aggregate=require('node:vm').runInNewContext(require('fs').readFileSync('Code.gs','utf8')+'\naggregate_');
const r=(timestamp,...values)=>({timestamp,values});
const a=aggregate([
r(3,'0007','12/25','1','15'),r(1,'0007','12/25','5','30'),
r(5,'0007','1/6','0','0'),r(6,'0010','12/25','2','10'),
r(9,'9999','12/25','7','0'),r(10,'0007','1/7','1','0'),
r(11,'0007','12/25','2','60'),r(12,'7','12/25','4','0')
],['0007','0010']);
assert.equal(a.length,13);assert.equal(a[0].minutes,205);assert.equal(a[0].count,2);
assert.equal(a[12].count,1);assert.equal(a[12].minutes,0);
assert.equal(a[1].count,0);assert.ok(!JSON.stringify(a).includes('0007'));
console.log('OK');

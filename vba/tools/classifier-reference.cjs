const fs=require('fs'),path=require('path');
// Use the pinned upstream package installed for build-time reference generation only.
const root=path.dirname(require.resolve('shevchenko'));
const {FamilyNameClassifier}=require(root+'/anthroponym-declension/family-name-classifier/family-name-classifer.js');
const {ModelBundleLoader}=require(root+'/anthroponym-declension/family-name-classifier/model-bundle-loader.js');
const cache=require(root+'/anthroponym-declension/family-name-classifier/cache/incorrect-predictions.json.js').default;
const model=new FamilyNameClassifier(new ModelBundleLoader());
const cases=JSON.parse(fs.readFileSync(path.join(__dirname,'../test/cases.json'),'utf8'));
const endings=['ой','ий','ій','их','а','я'];
const prefixes=['Біл','Чорн','Крив','Довг','Кравц','Козак','Петрен','Слюсар','Шевчен','Ковал','Мельник','Зелен','Син','Риб','Сух','Мор','Золот','Гнат','Зуб','Пал','Остап','Степан','Мал','Велик','Петров','Терн'];
const words=[...new Set([...cases.flatMap(c=>c.familyName.split('-')),...Object.keys(cache),...prefixes.flatMap(p=>endings.map(e=>p+e))])];
(async()=>{const out=[];for(const word of words)out.push({word,wordClass:(await model.classify(word)).wordClass});fs.writeFileSync(path.join(__dirname,'../test/classifier-reference.json'),JSON.stringify(out,null,2)+'\n')})();

import com.healthmarketscience.jackcess.Column;
import com.healthmarketscience.jackcess.ColumnBuilder;
import com.healthmarketscience.jackcess.DataType;
import com.healthmarketscience.jackcess.IndexBuilder;
import com.healthmarketscience.jackcess.Database;
import com.healthmarketscience.jackcess.DatabaseBuilder;
import com.healthmarketscience.jackcess.Row;
import com.healthmarketscience.jackcess.Table;
import com.healthmarketscience.jackcess.TableBuilder;
import com.healthmarketscience.jackcess.complex.Attachment;
import com.healthmarketscience.jackcess.complex.ComplexValueForeignKey;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.time.LocalDateTime;
import java.util.Arrays;
import java.util.HashMap;
import java.util.HashSet;
import java.util.Set;
import java.util.Map;

/** Public technical ACE2010 attachment corpus; no business or personal data. */
public final class JetAttachmentReference {
    private static void require(boolean value,String label) {
        if(!value) throw new IllegalStateException(label);
    }
    public static void main(String[] args) throws Exception {
        if(args.length!=1) throw new IllegalArgumentException("Expected new fixture directory");
        Path directory=Path.of(args[0]);Files.createDirectory(directory);
        Path target=directory.resolve("attachment-probe.accdb");
        byte[] raw={0,(byte)255,1,13,10};
        byte[] compressed=new byte[4097];for(int i=0;i<compressed.length;++i) compressed[i]=(byte)(i%17);
        byte[] large=new byte[16391];for(int i=0;i<large.length;++i) large[i]=(byte)(i*31+17);
        Map<String,byte[]> expected=new HashMap<>();expected.put("raw.png",raw);expected.put("compressed.txt",compressed);expected.put("empty.txt",new byte[0]);expected.put("large.png",large);
        LocalDateTime stamp=LocalDateTime.of(2024,2,29,12,34,56);
        try(Database db=DatabaseBuilder.create(Database.FileFormat.V2010,target.toFile())) {
            Table table=new TableBuilder("attachment_probe").addColumn(new ColumnBuilder("id",DataType.LONG).setAutoNumber(true))
                .addColumn(new ColumnBuilder("files").setAttachment())
                .addIndex(new IndexBuilder("AttachmentPrimary").addColumns("id").setPrimaryKey()).toTable(db);
            for(int i=1;i<=4;++i) {
                Object[] added=table.addRow(Column.AUTO_NUMBER,Column.AUTO_NUMBER);
                require(((Number)added[0]).intValue()==i,"scalar AutoNumber allocation");
            }
            Row highest=null;
            for(Row row:table) if(row.getInt("id")==4) highest=row;
            require(highest!=null,"allocated highest parent");
            table.deleteRow(highest);
            for(Row row:table) {
                int id=row.getInt("id");ComplexValueForeignKey key=(ComplexValueForeignKey)row.get("files");
                if(id==1) {
                    key.addAttachment(null,"raw.png","png",raw,stamp,0);
                    key.addAttachment(null,"compressed.txt","txt",compressed,stamp,0);
                } else if(id==2) {key.addAttachment(null,"empty.txt","txt",new byte[0],stamp,0);key.addAttachment(null,"large.png","png",large,stamp,0);}
            }
        }
        // The last allocated ID is not the highest surviving row. Inspect the
        // next allocation on a separate copy, never on the source fixture.
        byte[] sourceDigest=JetCounterStateReference.digest(target);
        Path counterCopy=directory.resolve("counter-check.accdb");
        Files.copy(target,counterCopy);
        try(Database db=new DatabaseBuilder(counterCopy.toFile()).open()) {
            Object[] next=db.getTable("attachment_probe").addRow(Column.AUTO_NUMBER,Column.AUTO_NUMBER);
            require(((Number)next[0]).intValue()==5,"independent next scalar AutoNumber");
        }
        Files.delete(counterCopy);
        require(Arrays.equals(sourceDigest,JetCounterStateReference.digest(target)),"source unchanged by counter probe");
        int count=0;
        Set<Integer> rows=new HashSet<>(), foreignKeys=new HashSet<>();
        StringBuilder parents=new StringBuilder(), records=new StringBuilder();
        try(Database db=new DatabaseBuilder(target.toFile()).setReadOnly(true).open()) {
            require(db.getFileFormat()==Database.FileFormat.V2010,"ACE2010 file format");
            Table table=db.getTable("attachment_probe");
            for(Row row:table) {
                int id=row.getInt("id");ComplexValueForeignKey key=(ComplexValueForeignKey)row.get("files");
                require(id>=1 && id<=3 && rows.add(id) && foreignKeys.add(key.intValue()),"distinct parent rows and complex keys");
                parents.append(id).append('\t').append(key.intValue()).append('\n');
                var attachments=key.getAttachments();require(attachments.size()==(id==1||id==2?2:0),"row attachment count");
                for(Attachment attachment:attachments) {
                    String name=attachment.getFileName();byte[] known=expected.remove(name);
                    require(known!=null && Arrays.equals(known,attachment.getFileData()),"reopened attachment payload");
                    require((id==1&&(name.equals("raw.png")||name.equals("compressed.txt")))||(id==2&&(name.equals("empty.txt")||name.equals("large.png"))),"row association");
                    Files.write(directory.resolve(name+".encoded"),attachment.getEncodedFileData(),StandardOpenOption.CREATE_NEW);
                    Files.write(directory.resolve(name+".payload"),known,StandardOpenOption.CREATE_NEW);
                    require(attachment.getComplexValueForeignKey().intValue()==key.intValue(),"attachment foreign key");
                    records.append(id).append('\t').append(key.intValue()).append('\t').append(attachment.getId().intValue()).append('\t').append(name).append('\n');
                    ++count;
                }
            }
        }
        require(count==4 && expected.isEmpty() && rows.size()==3,"all expected attachments checked");
        Files.writeString(directory.resolve("parents.tsv"),parents.toString(),StandardOpenOption.CREATE_NEW);
        Files.writeString(directory.resolve("attachment-keys.tsv"),records.toString(),StandardOpenOption.CREATE_NEW);
        System.out.println("Verified independent ACE2010 attachment wrappers (raw, deflated, empty, multi-page)");
    }
}

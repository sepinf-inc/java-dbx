package dpf.sp.gpinf.indexer.parsers;

import static org.junit.Assert.assertTrue;

import org.apache.tika.mime.MediaType;
import org.apache.tika.parser.ParseContext;
import org.junit.Test;

public class OutlookDBXParserImplTest {

    @Test
    public void getSupportedTypesIncludesOutlookDbx() {
        OutlookDBXParserImpl parser = new OutlookDBXParserImpl();

        assertTrue(parser.getSupportedTypes(new ParseContext()).contains(MediaType.application("outlook-dbx")));
    }
}

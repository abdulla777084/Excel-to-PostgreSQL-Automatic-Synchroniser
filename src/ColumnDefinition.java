public class ColumnDefinition {
    private String name;
    private String type;
    private int length;
    private int precision;
    private int scale;
    private boolean isMandatory;
    private boolean isKey;
    public ColumnDefinition(String name, String type, int length, int precision, int scale, boolean isMandatory, boolean isKey) {
        this.name = name;
        this.type = type;
        this.length = length;
        this.precision = precision;
        this.scale = scale;
        this.isMandatory = isMandatory;
        this.isKey = isKey;
    }
    public String getName() {
        return name;
    }
    public void setName(String name) {
        this.name = name;
    }
    public String getType() {
        return type;
    }
    public void setType(String type) {
        this.type = type;
    }
    public int getLength() {
        return length;
    }
    public void setLength(int length) {
        this.length = length;
    }
    public int getPrecision() {
        return precision;
    }
    public void setPrecision(int precision) {
        this.precision = precision;
    }
    public int getScale() {
        return scale;
    }
    public void setScale(int scale) {
        this.scale = scale;
    }
    public boolean isMandatory() {
        return isMandatory;
    }
    public void setMandatory(boolean mandatory) {
        isMandatory = mandatory;
    }
    public boolean isKey() {
        return isKey;
    }
    public void setKey(boolean key) {
        isKey = key;
    }
}


